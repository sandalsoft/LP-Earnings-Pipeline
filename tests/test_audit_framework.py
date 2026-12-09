"""Unit tests for the two-layer Validation & Auto-Remediation Framework (`src/audit_framework.py`).

Verifies both:
  1. Zero open errors/warnings on clean rendered workbooks (`AMZN`, `AAPL`, `Master`).
  2. Deterministic detection AND auto-remediation of injected bundle-level and `.xlsx`-level defects
     across all four reporting rules (prior FCF `$4,596M` bug, negative-expense YoY `%` sign inversion,
     P&L waterfall gaps, misplaced YoY-only `%` KPIs, TTM period-scope mismatches, dirty merged omission
     placeholders, font-color discipline, PR superlatives, safe-harbor boilerplate, and vendor telemetry).
"""

from __future__ import annotations

import json
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font

from schemas import CitedHighlight, CitedNumber, CitedText, DocumentExtractionBundle, OperationalKPI
from src.audit_framework import (
    BundleGateError,
    ExcelSheetEvaluator,
    WorkbookValidationError,
    audit_and_fix_bundle,
    audit_workbook,
    enforce_bundle_gate,
    publish_validated_workbook,
)
from src.excel_writer import (
    build_issuer_workbook,
    write_issuer_workbook,
    write_master_comp_workbook,
)
from src.validate import validate_bundle

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
REPO_ROOT = Path(__file__).resolve().parent.parent

# Rule IDs owned by the structural/formula layer (must be clean on freshly rendered workbooks)
STRUCTURAL_RULE_IDS = frozenset(
    {
        "R1_FCF_PRIOR_MISMATCH",
        "R1_EXPENSE_SIGN_INVERSION",
        "R1_PNL_WATERFALL_GAP",
        "R1_CROSS_SHEET_TIEOUT",
        "R1_RESTRICTED_CASH_BRIDGE",
        "R1_FORMULA_ERROR",
        "R1_COLOR_DISCIPLINE",
        "R1_DUPLICATE_LINE_ITEM",
        "R1_PERIOD_SCOPE_MISMATCH",
        "R1_ASYMMETRIC_TAB_PERIODS",
        "R1_BOUNDS_VIOLATION",
        "R1_PROVENANCE_BOUNDS",
        "R1_SIGN_FLIP_LOGIC",
        "R1_EMPTY_SUM_ZERO_TRAP",
        "R2_YOY_ONLY_MISPLACED",
        "R3_PROMOTIONAL_SUPERLATIVE",
        "R3_SAFE_HARBOR_BOILERPLATE",
        "R4_DIRTY_OMISSION_PLACEHOLDER",
    }
)


def _load_bundles():
    amzn = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "amzn_extracted.json").read_text(encoding="utf-8"))
    )
    aapl = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "aapl_extracted.json").read_text(encoding="utf-8"))
    )
    return amzn, aapl


def _find_row(ws, substring: str) -> int:
    for r in range(5, ws.max_row + 1):
        lbl = str(ws.cell(row=r, column=3).value or "")
        if substring.lower() in lbl.lower():
            return r
    raise AssertionError(f"Row containing {substring!r} not found on {ws.title}")


def test_clean_workbooks_pass_structural_audit_with_zero_errors(tmp_path: Path) -> None:
    amzn, aapl = _load_bundles()
    rep_amzn = validate_bundle(amzn)
    rep_aapl = validate_bundle(aapl)

    paths = [
        write_issuer_workbook(amzn, rep_amzn, tmp_path / "AMZN_Q4_2024.xlsx"),
        write_issuer_workbook(aapl, rep_aapl, tmp_path / "AAPL_FQ3_2024.xlsx"),
        write_master_comp_workbook(
            [amzn, aapl],
            {"AMZN": rep_amzn, "AAPL": rep_aapl},
            tmp_path / "LP_Portfolio_Comp_Master.xlsx",
        ),
    ]

    for p in paths:
        audit_rep = audit_workbook(p, fix=False, check_source=False)
        assert audit_rep.error_count == 0, f"Unexpected errors in {p.name}: {audit_rep.issues}"
        structural = [i for i in audit_rep.issues if i.rule_id in STRUCTURAL_RULE_IDS]
        assert not structural, f"Unexpected structural issues in {p.name}: {structural}"


def test_bundle_auditor_identifies_and_auto_fixes_all_four_rule_categories() -> None:
    amzn, _ = _load_bundles()

    # Inject Rule 1: negative tax provision & missing prior cumulative PPE proceeds ($4,596M)
    amzn.financials.current_quarter.income_tax_provision.value = Decimal("-2325")
    amzn.cash_flow.cum_prior_ppe_sales_and_incentives_proceeds = CitedNumber()

    # Inject Rule 1 + Rule 2: TTM KPI in Financials quarterly KPIs & YoY-only paid units in `value`
    amzn.financials.operational_kpis.append(
        OperationalKPI(
            metric_name="Operating cash flow -- trailing twelve months (TTM)",
            period_label="Q4 2024",
            period_scope="Q_3M",
            metric_kind="level",
            value=CitedNumber(value=Decimal("115877"), page=10),
            unit="usd_millions",
        )
    )
    amzn.financials.operational_kpis.append(
        OperationalKPI(
            metric_name="WW paid units -- Y/Y growth",
            period_label="Q4 2024",
            period_scope="Q_3M",
            metric_kind="level",
            value=CitedNumber(value=Decimal("11"), page=12),
            yoy_pct_disclosed=CitedNumber(),
            unit="percent",
        )
    )

    # Inject Rule 3: PR superlatives (1 pure puffery, 1 quantified Kindle fact) & SEC safe-harbor boilerplate
    amzn.financials.qualitative_highlights.extend(
        [
            CitedHighlight(
                category="Prime",
                summary=CitedText(value="Amazon delivered at its fastest speeds ever for Prime members in 2024.", page=2),
            ),
            CitedHighlight(
                category="Devices",
                summary=CitedText(
                    value="Amazon had the biggest Q4 for Kindle device sales in over a decade, with a new lineup of Kindles driving a 30% year-over-year increase in devices sold.",
                    page=2,
                ),
            ),
        ]
    )
    amzn.guidance.qualitative_outlook_and_risks.append(
        CitedHighlight(
            category="Safe Harbor",
            summary=CitedText(
                value="Forward-looking statements are subject to substantial uncertainty and actual results could differ.",
                page=3,
            ),
        )
    )

    fixed_bundle, issues = audit_and_fix_bundle(amzn, fix=True)
    rule_ids = {i.rule_id for i in issues}
    assert "R1_EXPENSE_SIGN_INVERSION" in rule_ids
    assert "R1_FCF_PRIOR_MISMATCH" in rule_ids
    assert "R1_PERIOD_SCOPE_MISMATCH" in rule_ids
    assert "R2_YOY_ONLY_MISPLACED" in rule_ids
    assert "R3_PROMOTIONAL_SUPERLATIVE" in rule_ids
    assert "R3_SAFE_HARBOR_BOILERPLATE" in rule_ids

    # Verify post-fix values on `fixed_bundle`
    assert fixed_bundle.financials.current_quarter.income_tax_provision.value == Decimal("2325")
    assert fixed_bundle.cash_flow.cum_prior_ppe_sales_and_incentives_proceeds.value == Decimal("4596")
    assert not any("trailing twelve months" in k.metric_name.lower() for k in fixed_bundle.financials.operational_kpis)

    paid_kpis = [k for k in fixed_bundle.financials.operational_kpis if "ww paid units" in k.metric_name.lower()]
    assert any(k.metric_kind == "yoy_growth_only" and k.value.value is None and k.yoy_pct_disclosed.value == Decimal("11") for k in paid_kpis)

    hl_texts = [h.summary.value or "" for h in fixed_bundle.financials.qualitative_highlights]
    assert not any("fastest speeds ever" in t.lower() for t in hl_texts)
    assert any("30% year-over-year" in t and "biggest" not in t.lower() for t in hl_texts)

    risk_texts = [r.summary.value or "" for r in fixed_bundle.guidance.qualitative_outlook_and_risks]
    assert not any("substantial uncertainty" in t.lower() for t in risk_texts)


def test_workbook_auditor_identifies_and_repairs_xlsx_defects_in_place(tmp_path: Path) -> None:
    amzn, aapl = _load_bundles()
    amzn_xlsx = write_issuer_workbook(amzn, validate_bundle(amzn), tmp_path / "AMZN_Broken.xlsx")
    aapl_xlsx = write_issuer_workbook(aapl, validate_bundle(aapl), tmp_path / "AAPL_Broken.xlsx")

    # 1. Inject legacy `.xlsx` defects into AMZN_Broken.xlsx
    wb_amzn = load_workbook(amzn_xlsx, data_only=False)
    ws_cf = wb_amzn["Cash Flow"]
    r_proc = _find_row(ws_cf, "Proceeds from Property")
    r_gcap = _find_row(ws_cf, "Gross CapEx")
    r_ncap = _find_row(ws_cf, "Net CapEx")
    r_dfcf = _find_row(ws_cf, "Free Cash Flow — Derived")

    # Re-create the $4,596M FY23 FCF bug and blank Q4 2023 Net CapEx / FCF
    ws_cf[f"I{r_proc}"].value = None
    ws_cf[f"I{r_ncap}"].value = f'=IF(ISBLANK(I{r_gcap}),"",I{r_gcap})'
    ws_cf[f"F{r_ncap}"].value = None
    ws_cf[f"F{r_dfcf}"].value = None

    # Inject misplaced YoY-only paid units in Col E + editorial subtitle + vendor comment + wrong font color
    ws_fin = wb_amzn["Financials"]
    ws_fin["A2"].value = "Blue = Reducto V3 extracted source literal | Zero-Hallucination Policy"
    ws_fin["E6"].font = Font(name="Calibri", size=10, color="000000")  # Literal in black instead of blue!
    ws_fin["E6"].comment = Comment("Source: AMZN p.6\nConfidence: 0.99", "Reducto V3")
    r_units = _find_row(ws_fin, "paid units")
    ws_fin[f"E{r_units}"].value = 0.11
    ws_fin[f"E{r_units}"].font = Font(name="Calibri", size=10, color="0000FF")
    ws_fin[f"H{r_units}"].value = f'=IF(OR(ISBLANK(E{r_units}),ISBLANK(F{r_units})),"",(E{r_units}-F{r_units})/ABS(F{r_units}))'
    ws_fin[f"H{r_units}"].font = Font(name="Calibri", size=10, color="000000")
    wb_amzn.save(amzn_xlsx)

    # Verify read-only audit catches all injected AMZN workbook issues
    pre_amzn = audit_workbook(amzn_xlsx, fix=False, check_source=False)
    pre_amzn_rules = {i.rule_id for i in pre_amzn.issues}
    assert "R1_FCF_PRIOR_MISMATCH" in pre_amzn_rules
    assert "R2_YOY_ONLY_MISPLACED" in pre_amzn_rules
    assert "R3_EDITORIAL_TELEMETRY" in pre_amzn_rules
    assert "R1_COLOR_DISCIPLINE" in pre_amzn_rules
    assert pre_amzn.error_count >= 3

    # Apply in-place auto-fix and verify every injected defect is repaired + exact repaired math!
    injected_amzn = {"R1_FCF_PRIOR_MISMATCH", "R2_YOY_ONLY_MISPLACED", "R3_EDITORIAL_TELEMETRY", "R1_COLOR_DISCIPLINE"}
    fix_amzn = audit_workbook(amzn_xlsx, fix=True, check_source=False)
    assert fix_amzn.error_count == 0
    assert not [i for i in fix_amzn.issues if i.rule_id in injected_amzn and not i.auto_fixed]
    assert fix_amzn.fixed_count >= 5

    post_amzn = audit_workbook(amzn_xlsx, fix=False, check_source=False)
    assert not [i for i in post_amzn.issues if i.rule_id in injected_amzn]

    wb_amzn_fixed = load_workbook(amzn_xlsx, data_only=False)
    ev_cf = ExcelSheetEvaluator(wb_amzn_fixed["Cash Flow"])
    assert ev_cf.eval_cell(f"I{r_proc}") == 4596
    assert ev_cf.eval_cell(f"I{r_ncap}") == 48133.0
    assert ev_cf.eval_cell(f"I{r_dfcf}") == 36813.0
    assert round(ev_cf.eval_cell(f"J{r_dfcf}"), 4) == round((38219 - 36813) / 36813, 4)
    assert ev_cf.eval_cell(f"F{r_ncap}") == 13353.0
    assert ev_cf.eval_cell(f"F{r_dfcf}") == 29112.0
    assert wb_amzn_fixed["Financials"][f"E{r_units}"].value is None
    assert wb_amzn_fixed["Financials"][f"H{r_units}"].value == 0.11

    # 2. Inject negative-expense YoY % sign inversion & dirty merged Guidance placeholder into AAPL_Broken.xlsx
    wb_aapl = load_workbook(aapl_xlsx, data_only=False)
    ws_seg = wb_aapl["Segments"]
    r_rd = _find_row(ws_seg, "Reconciling Item: Research and development")
    ws_seg[f"K{r_rd}"].value = f"=(I{r_rd}-J{r_rd})/ABS(J{r_rd})"  # Inverts +7.6% to -7.6%!

    ws_g = wb_aapl["Guidance"]
    insert_r = ws_g.max_row + 1
    ws_g.cell(row=insert_r, column=1, value="Apple Inc.")
    ws_g.cell(row=insert_r, column=2, value="AAPL")
    ws_g.cell(row=insert_r, column=3, value="Quantitative Revenue Guidance")
    ws_g.cell(row=insert_r, column=4, value="Omitted")
    ws_g.cell(row=insert_r, column=5, value="Not disclosed in SEC Form 10-Q — intentionally omitted.")
    ws_g.merge_cells(start_row=insert_r, start_column=5, end_row=insert_r, end_column=9)
    ws_g.cell(row=insert_r, column=10, value="Derived / Formula")
    wb_aapl.save(aapl_xlsx)

    pre_aapl = audit_workbook(aapl_xlsx, fix=False, check_source=False)
    pre_aapl_rules = {i.rule_id for i in pre_aapl.issues}
    assert "R1_EXPENSE_SIGN_INVERSION" in pre_aapl_rules
    assert "R4_DIRTY_OMISSION_PLACEHOLDER" in pre_aapl_rules

    injected_aapl = {"R1_EXPENSE_SIGN_INVERSION", "R4_DIRTY_OMISSION_PLACEHOLDER"}
    fix_aapl = audit_workbook(aapl_xlsx, fix=True, check_source=False)
    assert fix_aapl.error_count == 0
    assert not [i for i in fix_aapl.issues if i.rule_id in injected_aapl and not i.auto_fixed]

    wb_aapl_fixed = load_workbook(aapl_xlsx, data_only=False)
    ev_seg = ExcelSheetEvaluator(wb_aapl_fixed["Segments"])
    assert round(ev_seg.eval_cell(f"K{r_rd}"), 3) == 0.076
    assert len(wb_aapl_fixed["Guidance"].merged_cells.ranges) < len(ws_g.merged_cells.ranges)


def test_structural_detectors_flag_pnl_waterfall_gap_and_cross_sheet_mismatch(tmp_path: Path) -> None:
    amzn, _ = _load_bundles()
    amzn_xlsx = write_issuer_workbook(amzn, validate_bundle(amzn), tmp_path / "AMZN_Gap.xlsx")

    wb = load_workbook(amzn_xlsx, data_only=False)
    ws_fin = wb["Financials"]
    r_eq = _find_row(ws_fin, "Equity-Method Investment")
    ws_fin[f"E{r_eq}"].value = None  # Drop $(20)M equity-method line -> creates $20M P&L waterfall gap!

    ws_seg = wb["Segments"]
    ws_seg["E6"].value = 100000  # Corrupt North America Q4 sales so Segments != Financials Total Net Sales
    wb.save(amzn_xlsx)

    rep = audit_workbook(amzn_xlsx, fix=False, check_source=False)
    rules = {i.rule_id for i in rep.issues}
    assert "R1_PNL_WATERFALL_GAP" in rules
    assert "R1_CROSS_SHEET_TIEOUT" in rules


def test_completeness_consistency_and_source_checks_find_second_review_issues(tmp_path: Path) -> None:
    """Each of the 10 issues from the second manual review must be detected automatically."""
    amzn, aapl = _load_bundles()
    rep_amzn, rep_aapl = validate_bundle(amzn), validate_bundle(aapl)
    amzn_xlsx = write_issuer_workbook(amzn, rep_amzn, tmp_path / "AMZN_Q4_2024.xlsx")
    aapl_xlsx = write_issuer_workbook(aapl, rep_aapl, tmp_path / "AAPL_FQ3_2024.xlsx")
    master_xlsx = write_master_comp_workbook(
        [amzn, aapl], {"AMZN": rep_amzn, "AAPL": rep_aapl}, tmp_path / "LP_Portfolio_Comp_Master.xlsx"
    )

    amzn_rep = audit_workbook(amzn_xlsx, source_dir=REPO_ROOT)
    aapl_rep = audit_workbook(aapl_xlsx, source_dir=REPO_ROOT)
    master_rep = audit_workbook(master_xlsx, source_dir=REPO_ROOT)

    def has(rep, rule_id: str, *needles: str) -> bool:
        return any(
            i.rule_id == rule_id
            and all(n.lower() in f"{i.location} {i.message} {i.expected_value}".lower() for n in needles)
            for i in rep.issues
        )

    # 1. AAPL Cash Flow prior CFS ending cash blank while the block shows prior balances
    assert has(aapl_rep, "R1_PRIOR_PERIOD_GAP", "Cash Flow!I", "CFS Ending Cash")
    # 2. AAPL 9M buybacks shown as 70,611 / 70,000 / 69,866 with no reconciling note
    assert has(aapl_rep, "R1_CROSS_TAB_METRIC_INCONSISTENCY", "70,611", "69,866")
    # 3. AMZN paid units Q4 2023 (12%) disclosed on p. 12 but missing
    assert has(amzn_rep, "R1_PRIOR_PERIOD_GAP", "Financials!F", "Q4 2023 = 12")
    # 4. Master mixes thousands and millions share counts in the same columns
    assert has(master_rep, "R1_UNIT_INCONSISTENCY", "thousands", "millions")
    # 5. AAPL segment operating income cited to p. 17 instead of p. 15
    assert has(aapl_rep, "R1_CITATION_PAGE_MISMATCH", "Segments!", "p. 17", "Cite p. 15")
    # 6. AMZN Kindle +30% and Prime >65% YoY-only disclosures dropped
    assert has(amzn_rep, "R2_YOY_ONLY_DROPPED", "30%", "Kindle")
    assert has(amzn_rep, "R2_YOY_ONLY_DROPPED", "65%", "Prime")
    # 7. AMZN International FY ex-FX growth (+10%) has no ex-FX cell
    assert has(amzn_rep, "R2_EX_FX_DISCLOSED_MISSING", "International", "10%")
    # 8. Residual marketing claims
    assert has(amzn_rep, "R3_MARKETING_CLAIM", "ultra-low")
    assert has(amzn_rep, "R3_MARKETING_CLAIM", "price-performance")
    # 9. Pipeline metadata / methodology prose on Notes
    assert has(amzn_rep, "R3_PIPELINE_METADATA", "SHA-256")
    assert has(amzn_rep, "R3_PIPELINE_METADATA", "Column Order")
    assert has(amzn_rep, "R3_PIPELINE_METADATA", "statement figure used")
    assert has(aapl_rep, "R3_PIPELINE_METADATA", "yielding ~")
    # 10. Accounting-standard items on Guidance + omitted dividend policy
    assert has(aapl_rep, "R3_GUIDANCE_SCOPE", "Guidance!")
    assert has(aapl_rep, "R4_DISCLOSED_DATA_OMITTED", "intends to increase its dividend")

    # All new checks are advisory (WARNING) and never break the structural ERROR gate
    for rep in (amzn_rep, aapl_rep, master_rep):
        assert rep.error_count == 0


def test_source_checks_are_skipped_cleanly_when_pdfs_are_unavailable(tmp_path: Path) -> None:
    amzn, _ = _load_bundles()
    xlsx = write_issuer_workbook(amzn, validate_bundle(amzn), tmp_path / "AMZN_Q4_2024.xlsx")
    rep = audit_workbook(xlsx, check_source=False)
    source_rules = {"R1_CITATION_PAGE_MISMATCH", "R2_YOY_ONLY_DROPPED", "R2_EX_FX_DISCLOSED_MISSING", "R4_DISCLOSED_DATA_OMITTED"}
    assert not [i for i in rep.issues if i.rule_id in source_rules]


def test_bounds_and_logic_checks_detect_and_repair_domain_violations(tmp_path: Path) -> None:
    """Verify bundle & workbook bounds checks (100x % scaling, dilution, guidance ordering/midpoint,
    sales mix = 100%, provenance bbox/page/confidence) and formula logic checks (sign-flip guard,
    empty-range SUM zero-trap).
    """
    amzn, _ = _load_bundles()

    # 1. Bundle-level provenance & domain bounds checks
    bad_bundle = amzn.model_copy(deep=True)
    bad_bundle.financials.current_quarter.total_net_sales.page = 999
    bad_bundle.financials.current_quarter.total_net_sales.bbox = (-0.5, 0.1, 1.8, 0.2)
    bad_bundle.financials.current_quarter.total_net_sales.numerical_confidence = 99.6
    bad_bundle.guidance.revenue_guidance_low.value = Decimal("160000")  # > high 155,500
    bad_bundle.financials.current_quarter.weighted_avg_shares_diluted.value = Decimal("10000")  # < basic 10,552
    bad_bundle.cash_flow.q_gross_capex_ppe_purchases.value = Decimal("-27834")  # negative magnitude

    _, b_issues = audit_and_fix_bundle(bad_bundle, fix=False)
    b_rules = {i.rule_id for i in b_issues}
    assert "R1_PROVENANCE_BOUNDS" in b_rules
    assert "R1_BOUNDS_VIOLATION" in b_rules
    assert sum(1 for i in b_issues if i.rule_id == "R1_PROVENANCE_BOUNDS") >= 3
    assert sum(1 for i in b_issues if i.rule_id == "R1_BOUNDS_VIOLATION") >= 3

    # 2. Workbook-level bounds & logic checks + auto-repair
    xlsx = write_issuer_workbook(amzn, validate_bundle(amzn), tmp_path / "AMZN_Bounds.xlsx")
    wb = load_workbook(xlsx, data_only=False)

    # (a) 100x unscaled percentage literal (47.3 instead of 0.473) + Diluted Shares < Basic Shares
    ws_fin = wb["Financials"]
    r_gm = _find_row(ws_fin, "Gross Margin (% of Net Sales)")
    r_dsh = _find_row(ws_fin, "Weighted-Average Diluted Shares")
    ws_fin[f"E{r_gm}"].value = 47.3
    ws_fin[f"E{r_gm}"].font = Font(name="Calibri", size=10, color="0000FF")
    ws_fin[f"E{r_dsh}"].value = 9000  # < Basic 10,552

    # (b) Sign-flip logic violation on International Q4 Op. Income (-419 -> +1,315) + Sales Mix subtotal != 100%
    #     + Empty-range =SUM(...) zero-trap on an omitted comparative block
    ws_seg = wb["Segments"]
    r_intl = _find_row(ws_seg, "International")
    r_sub = _find_row(ws_seg, "Total Consolidated (Sum of Reportable Segments)")
    ws_seg[f"K{r_intl}"].value = f"=(I{r_intl}-J{r_intl})/ABS(J{r_intl})"  # Emits +413.8% instead of 'Loss-to-Profit'!
    ws_seg[f"H{r_sub}"].value = 0.85  # 85% != 100%
    ws_seg[f"H{r_sub}"].font = Font(name="Calibri", size=10, color="0000FF")
    # Inject bare =SUM(Z90:Z92) across empty cells on Segments Row 5
    ws_seg["M8"].value = "=SUM(Z90:Z92)"
    ws_seg["M8"].font = Font(name="Calibri", size=10, color="000000")

    # (c) Broken Guidance Midpoint formula on Net Sales Guidance Range
    ws_g = wb["Guidance"]
    r_gsales = _find_row(ws_g, "Net Sales Guidance Range")
    ws_g[f"H{r_gsales}"].value = f"=F{r_gsales}"  # Wrong midpoint (equals Low instead of AVERAGE(Low, High))

    wb.save(xlsx)

    rep = audit_workbook(xlsx, fix=False, check_source=False)
    w_rules = {i.rule_id for i in rep.issues}
    assert "R1_BOUNDS_VIOLATION" in w_rules
    assert "R1_SIGN_FLIP_LOGIC" in w_rules
    assert "R1_EMPTY_SUM_ZERO_TRAP" in w_rules
    assert sum(1 for i in rep.issues if i.rule_id == "R1_BOUNDS_VIOLATION") >= 4

    # Verify `--fix` auto-repairs sign-flip guard, empty-SUM zero trap, and Guidance midpoint formula!
    fix_rep = audit_workbook(xlsx, fix=True, check_source=False)
    assert any(i.rule_id == "R1_SIGN_FLIP_LOGIC" and i.auto_fixed for i in fix_rep.issues)
    assert any(i.rule_id == "R1_EMPTY_SUM_ZERO_TRAP" and i.auto_fixed for i in fix_rep.issues)
    assert any(
        i.rule_id == "R1_BOUNDS_VIOLATION" and i.location == f"Guidance!H{r_gsales}" and i.auto_fixed
        for i in fix_rep.issues
    )

    wb_fixed = load_workbook(xlsx, data_only=False)
    assert ExcelSheetEvaluator(wb_fixed["Segments"]).eval_cell(f"K{r_intl}") == "Loss-to-Profit"
    assert ExcelSheetEvaluator(wb_fixed["Segments"]).eval_cell("M8") == ""
    assert ExcelSheetEvaluator(wb_fixed["Guidance"]).eval_cell(f"H{r_gsales}") == 153250.0


def test_packaged_audit_skill_and_cli_runner_execute_end_to_end(tmp_path: Path) -> None:
    """Verify `.agents/skills/earnings-workbook-auditor/` packaging and unified CLI execution."""
    import subprocess
    import sys

    skill_dir = REPO_ROOT / ".agents" / "skills" / "earnings-workbook-auditor"
    skill_md = skill_dir / "SKILL.md"
    catalog_md = skill_dir / "references" / "rule_catalog.md"
    runner_py = skill_dir / "scripts" / "run_audit.py"

    assert skill_md.is_file()
    assert catalog_md.is_file()
    assert runner_py.is_file()

    md_text = skill_md.read_text(encoding="utf-8")
    assert md_text.startswith("---\nname: earnings-workbook-auditor\n")
    assert "description:" in md_text

    amzn, aapl = _load_bundles()
    amzn_xlsx = write_issuer_workbook(amzn, validate_bundle(amzn), tmp_path / "AMZN_Q4_2024.xlsx")
    aapl_xlsx = write_issuer_workbook(aapl, validate_bundle(aapl), tmp_path / "AAPL_FQ3_2024.xlsx")
    report_json = tmp_path / "unified_audit_report.json"

    proc = subprocess.run(
        [
            sys.executable,
            str(runner_py),
            "--offline-fixtures",
            "--xlsx",
            str(amzn_xlsx),
            str(aapl_xlsx),
            "--no-source",
            "--report-json",
            str(report_json),
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, f"Skill CLI failed:\nSTDOUT:\n{proc.stdout}\nSTDERR:\n{proc.stderr}"
    data = json.loads(report_json.read_text(encoding="utf-8"))
    assert data["summary"]["accounting_fail_count"] == 0
    assert data["summary"]["open_error_count"] == 0
    assert len(data["accounting_reports"]) == 2
    assert len(data["workbook_reports"]) == 2


def test_gate1_pre_render_pdf_citation_healing_and_quarantine(tmp_path: Path) -> None:
    """Gate 1: `audit_and_fix_bundle(..., pdf_path=...)` heals mis-anchored PDF citations + bboxes
    before PDF/Excel rendering, and `enforce_bundle_gate` quarantines invalid bundles without rendering.
    """
    import pytest

    amzn, _ = _load_bundles()
    amzn_pdf = REPO_ROOT / "AMZN-Q4-2024-Earnings-Release.pdf"
    assert amzn.financials.cumulative_period is not None
    assert amzn.financials.cumulative_period.stock_based_compensation_expense.page == 12

    healed, issues = audit_and_fix_bundle(amzn, fix=True, pdf_path=amzn_pdf)
    assert healed.financials.cumulative_period is not None
    healed_sbc = healed.financials.cumulative_period.stock_based_compensation_expense
    assert healed_sbc.page == 5
    assert healed_sbc.bbox is not None
    assert any(i.rule_id == "R1_CITATION_PAGE_MISMATCH" and i.auto_fixed for i in issues)

    # Inject unfixable bundle bounds violation (100x scaled margin 4730% & Diluted EPS > Basic EPS) -> Gate 1 blocks
    broken = amzn.model_copy(deep=True)
    broken.financials.current_quarter.disclosed_operating_margin_pct.value = Decimal("1130")  # > 100%
    broken.financials.current_quarter.eps_diluted.value = Decimal("2.50")  # > basic 1.90
    fixed_broken, b_issues = audit_and_fix_bundle(broken, fix=True, pdf_path=amzn_pdf)
    rep = validate_bundle(fixed_broken)

    with pytest.raises(BundleGateError) as exc_info:
        enforce_bundle_gate(fixed_broken, b_issues, rep, out_dir=tmp_path)

    assert exc_info.value.quarantined_path.is_file()
    assert exc_info.value.quarantined_path == tmp_path / "quarantine" / "AMZN_failed_bundle.json"


def test_gate2_in_memory_publish_promotes_clean_and_quarantines_invalid(tmp_path: Path) -> None:
    """Gate 2: `publish_validated_workbook` validates `openpyxl.Workbook` in memory, atomically promotes
    clean workbooks, and diverts invalid workbooks to `out/quarantine/` without writing to `out/`.
    """
    import pytest

    amzn, _ = _load_bundles()
    rep = validate_bundle(amzn)

    # 1. Clean workbook -> atomically published to `out/`, no staging or quarantine files left behind
    clean_out = tmp_path / "out" / "AMZN_Q4_2024.xlsx"
    clean_wb = build_issuer_workbook(amzn, rep)
    pub_rep = publish_validated_workbook(clean_wb, clean_out, fix=True, check_source=False)
    assert pub_rep.published is True
    assert pub_rep.error_count == 0
    assert clean_out.is_file()
    assert not list((tmp_path / "out").glob(".staging_*"))
    assert not (tmp_path / "out" / "quarantine").exists()

    # 2. Unfixable workbook error (broken P&L waterfall in memory) -> diverted to `out/quarantine/`, never written to `out/`
    bad_out = tmp_path / "out" / "AMZN_Bad.xlsx"
    bad_wb = build_issuer_workbook(amzn, rep)
    r_eq = _find_row(bad_wb["Financials"], "Equity-Method Investment")
    bad_wb["Financials"][f"E{r_eq}"].value = None  # Creates $20M P&L waterfall gap

    with pytest.raises(WorkbookValidationError) as exc_info:
        publish_validated_workbook(bad_wb, bad_out, fix=True, check_source=False)

    assert not bad_out.exists(), "Broken workbook must never be published to out/!"
    assert exc_info.value.quarantined_path == tmp_path / "out" / "quarantine" / "AMZN_Bad.xlsx"
    assert exc_info.value.quarantined_path.is_file()
    assert exc_info.value.report.published is False
