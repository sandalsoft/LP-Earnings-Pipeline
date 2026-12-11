"""Offline programmatic verification of all 3 institutional Excel workbooks."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.worksheet.worksheet import Worksheet

from schemas import DocumentExtractionBundle
from src.excel_writer import (
    BI_FEED_HEADERS,
    BI_FEED_SHEET,
    BI_TABLE_NAME,
    PRESENTATION_SHEETS,
    REQUIRED_SHEETS,
    write_issuer_workbook,
    write_master_comp_workbook,
)
from src.validate import validate_bundle

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"

BANNED_CELL_PATTERNS = (
    re.compile(r"reducto", re.IGNORECASE),
    re.compile(r"job_id", re.IGNORECASE),
    re.compile(r"jobid://", re.IGNORECASE),
    re.compile(r"credit spend", re.IGNORECASE),
    re.compile(r"credits", re.IGNORECASE),
    re.compile(r"zero-hallucination", re.IGNORECASE),
    re.compile(r"confirming zero column drift", re.IGNORECASE),
    re.compile(r"forward-looking statements", re.IGNORECASE),
    re.compile(r"subject to substantial uncertainty", re.IGNORECASE),
    re.compile(r"inherently unpredictable", re.IGNORECASE),
    re.compile(r"actual results could differ", re.IGNORECASE),
    re.compile(r"historically experienced higher net sales", re.IGNORECASE),
    re.compile(r"\bthe company believes\b", re.IGNORECASE),
    re.compile(r"\bfastest speeds ever\b", re.IGNORECASE),
    re.compile(r"\brecord-breaking\b", re.IGNORECASE),
    re.compile(r"\bbiggest .* in over a decade\b", re.IGNORECASE),
    re.compile(r"\bworld['’]s largest\b", re.IGNORECASE),
    re.compile(r"\bmost successful yet\b", re.IGNORECASE),
)

CELL_REF_RE = re.compile(r"\$?[A-Z]{1,2}\$?\d+")


def _load_bundles_and_reports():
    amzn = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "amzn_extracted.json").read_text(encoding="utf-8"))
    )
    aapl = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "aapl_extracted.json").read_text(encoding="utf-8"))
    )
    rep_amzn = validate_bundle(amzn)
    rep_aapl = validate_bundle(aapl)
    return amzn, aapl, rep_amzn, rep_aapl


def _eval_excel_cell(ws: Worksheet, coord: str, _memo: dict[str, Any] | None = None) -> Any:
    """Lightweight recursive evaluator for rendered Excel arithmetic/IF formulas in tests."""
    memo = _memo if _memo is not None else {}
    clean_coord = coord.replace("$", "")
    if clean_coord in memo:
        return memo[clean_coord]

    r, c = coordinate_to_tuple(clean_coord)
    raw = ws.cell(row=r, column=c).value
    if not isinstance(raw, str) or not raw.startswith("="):
        memo[clean_coord] = raw
        return raw

    expr = raw[1:].strip()

    def eval_expr(s: str) -> Any:
        s = s.strip()
        if s == '""':
            return ""
        if s.startswith('"') and s.endswith('"'):
            return s[1:-1]

        # Handle top-level functions: IF, OR, AND, ISBLANK, ISNUMBER, ABS, AVERAGE, SUM, COUNT, IFERROR
        func_m = re.match(r"^([A-Z]+)\((.*)\)$", s)
        if func_m:
            fname = func_m.group(1)
            inner = func_m.group(2)
            # Check that the matching closing paren is actually at the end of `s`
            depth = 0
            in_str = False
            closed_early = False
            for ch in s[len(fname) + 1 : -1]:
                if ch == '"':
                    in_str = not in_str
                elif not in_str:
                    if ch == "(":
                        depth += 1
                    elif ch == ")":
                        depth -= 1
                        if depth < 0:
                            closed_early = True
                            break
            if not closed_early:
                args = _split_args(inner)
                if fname == "ISBLANK":
                    v = eval_expr(args[0])
                    return v is None or v == ""
                if fname == "ISNUMBER":
                    v = eval_expr(args[0])
                    return isinstance(v, (int, float)) and not isinstance(v, bool)
                if fname == "OR":
                    return any(bool(eval_expr(a)) for a in args)
                if fname == "AND":
                    return all(bool(eval_expr(a)) for a in args)
                if fname == "IF":
                    cond = eval_expr(args[0])
                    return eval_expr(args[1]) if cond else eval_expr(args[2])
                if fname == "IFERROR":
                    try:
                        val = eval_expr(args[0])
                        return eval_expr(args[1]) if val is None else val
                    except ZeroDivisionError:
                        return eval_expr(args[1])
                if fname == "ABS":
                    return abs(float(eval_expr(args[0])))
                if fname == "AVERAGE":
                    vals = [float(eval_expr(a)) for a in args]
                    return sum(vals) / len(vals)
                if fname in {"SUM", "COUNT"}:
                    nums: list[float] = []
                    for a in args:
                        if ":" in a:
                            start_c, end_c = a.replace("$", "").split(":")
                            r1, c1 = coordinate_to_tuple(start_c)
                            r2, c2 = coordinate_to_tuple(end_c)
                            for rr in range(r1, r2 + 1):
                                for cc in range(c1, c2 + 1):
                                    v = _eval_excel_cell(ws, ws.cell(row=rr, column=cc).coordinate, memo)
                                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                                        nums.append(float(v))
                        else:
                            v = eval_expr(a)
                            if isinstance(v, (int, float)) and not isinstance(v, bool):
                                nums.append(float(v))
                    return float(len(nums)) if fname == "COUNT" else sum(nums)

        # Replace nested function calls from innermost outward or evaluate arithmetic/comparisons
        # Substitute function calls inside arithmetic expressions
        expanded = _expand_inline_functions(s, eval_expr)
        # Replace cell references with numeric literals
        def repl_cell(m: re.Match[str]) -> str:
            ref = m.group(0).replace("$", "")
            v = _eval_excel_cell(ws, ref, memo)
            if v is None or v == "":
                return "0.0"
            return repr(float(v))

        py_expr = CELL_REF_RE.sub(repl_cell, expanded)
        py_expr = re.sub(r"(?<![<>!])=(?!=)", "==", py_expr)
        return eval(py_expr, {"__builtins__": {}}, {})

    res = eval_expr(expr)
    memo[clean_coord] = res
    return res


def _split_args(inner: str) -> list[str]:
    args: list[str] = []
    cur: list[str] = []
    depth = 0
    in_str = False
    for ch in inner:
        if ch == '"':
            in_str = not in_str
            cur.append(ch)
        elif not in_str and ch == "(":
            depth += 1
            cur.append(ch)
        elif not in_str and ch == ")":
            depth -= 1
            cur.append(ch)
        elif not in_str and depth == 0 and ch == ",":
            args.append("".join(cur).strip())
            cur = []
        else:
            cur.append(ch)
    if cur:
        args.append("".join(cur).strip())
    return args


def _expand_inline_functions(s: str, eval_fn: Any) -> str:
    func_pat = re.compile(r"\b(IF|OR|AND|ISBLANK|ISNUMBER|ABS|AVERAGE|SUM|COUNT|IFERROR)\(")
    while True:
        m = func_pat.search(s)
        if not m:
            return s
        start = m.start()
        open_p = m.end() - 1
        depth = 0
        in_str = False
        end_p = -1
        for i in range(open_p, len(s)):
            ch = s[i]
            if ch == '"':
                in_str = not in_str
            elif not in_str:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                    if depth == 0:
                        end_p = i
                        break
        assert end_p != -1, f"Unbalanced parentheses in {s}"
        sub_call = s[start : end_p + 1]
        val = eval_fn(sub_call)
        rep = '""' if val == "" else repr(val)
        s = s[:start] + rep + s[end_p + 1 :]


def _find_row_by_label(ws: Worksheet, substring: str, *, ticker: str | None = None) -> int:
    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "")
        lbl = str(ws.cell(row=r, column=3).value or "")
        if substring in lbl and (ticker is None or tkr == ticker):
            return r
    raise AssertionError(f"Could not find row matching {substring!r} (ticker={ticker}) on {ws.title}")


def test_all_three_workbooks_meet_wall_street_standards_and_ban_editorial_text(tmp_path: Path) -> None:
    amzn, aapl, rep_amzn, rep_aapl = _load_bundles_and_reports()

    amzn_xlsx = write_issuer_workbook(amzn, rep_amzn, tmp_path / "AMZN_Q4_2024.xlsx")
    aapl_xlsx = write_issuer_workbook(aapl, rep_aapl, tmp_path / "AAPL_FQ3_2024.xlsx")
    master_xlsx = write_master_comp_workbook(
        [amzn, aapl],
        {"AMZN": rep_amzn, "AAPL": rep_aapl},
        tmp_path / "LP_Portfolio_Comp_Master.xlsx",
    )

    for wb_path, is_master in [
        (amzn_xlsx, False),
        (aapl_xlsx, False),
        (master_xlsx, True),
    ]:
        wb = load_workbook(wb_path, data_only=False)
        assert tuple(wb.sheetnames) == REQUIRED_SHEETS

        blue_input_cells = 0
        black_formula_cells = 0
        comment_count = 0
        hyperlink_count = 0
        loss_to_profit_guards = 0

        for sheet_name in PRESENTATION_SHEETS:
            ws = wb[sheet_name]
            assert ws.freeze_panes == "A5"
            if is_master:
                assert ws.auto_filter.ref is not None

            # Row 2 subtitle must be neutral factual legend
            sub = str(ws.cell(row=2, column=1).value or "")
            assert "Amounts in USD millions" in sub
            assert "Blue = source literal; Black = formula." in sub

            for row in ws.iter_rows(min_row=1):
                for cell in row:
                    val = cell.value
                    # Scan every cell value and comment for banned boilerplate/PR/Reducto strings
                    if isinstance(val, str) and not val.startswith("="):
                        for pat in BANNED_CELL_PATTERNS:
                            assert not pat.search(val), (
                                f"Banned editorial/boilerplate pattern {pat.pattern!r} found in "
                                f"{wb_path.name} {sheet_name}!{cell.coordinate}: {val!r}"
                            )
                    if cell.row >= 5:
                        color = (cell.font.color.rgb if cell.font and cell.font.color else "") or ""
                        if isinstance(val, str) and val.startswith("="):
                            assert color.endswith("000000"), (
                                f"Formula cell {sheet_name}!{cell.coordinate} has non-black color {color}"
                            )
                            black_formula_cells += 1
                            if "Loss-to-Profit" in val:
                                loss_to_profit_guards += 1
                        elif isinstance(val, (int, float)) and sheet_name != "Notes":
                            assert color.endswith("0000FF"), (
                                f"Literal numeric cell {sheet_name}!{cell.coordinate} ({val}) is not blue: {color}"
                            )
                            blue_input_cells += 1

                        if cell.comment is not None:
                            comment_count += 1
                            assert "Source:" in cell.comment.text
                            assert "Confidence:" in cell.comment.text
                            assert "reducto" not in (cell.comment.author or "").lower()
                        if cell.hyperlink is not None:
                            hyperlink_count += 1
                            assert "reducto.ai" not in (cell.hyperlink.target or "").lower()

        # Verify Plane 2: `BI_Fact_Feed` tab and `tbl_Verified_KPIs` Named Table
        ws_bi = wb[BI_FEED_SHEET]
        assert ws_bi.freeze_panes == "A2"
        assert BI_TABLE_NAME in ws_bi.tables
        actual_bi_headers = tuple(ws_bi.cell(row=1, column=c).value for c in range(1, 15))
        assert actual_bi_headers == BI_FEED_HEADERS
        assert ws_bi.max_row >= 25
        for r in range(2, ws_bi.max_row + 1):
            val_formula = ws_bi.cell(row=r, column=7).value
            assert isinstance(val_formula, str) and val_formula.startswith("=") and "!" in val_formula
            val_color = (ws_bi.cell(row=r, column=7).font.color.rgb if ws_bi.cell(row=r, column=7).font.color else "")
            assert val_color.endswith("000000")
            for c in range(1, 15):
                cell_v = ws_bi.cell(row=r, column=c).value
                if isinstance(cell_v, str) and not cell_v.startswith("="):
                    for pat in BANNED_CELL_PATTERNS:
                        assert not pat.search(cell_v), (
                            f"Banned pattern {pat.pattern!r} found in {wb_path.name} BI_Fact_Feed!R{r}C{c}: {cell_v!r}"
                        )

        assert blue_input_cells >= 45
        assert black_formula_cells >= 45
        assert comment_count >= 40
        assert hyperlink_count >= 25
        assert loss_to_profit_guards >= 10

        expected_charts = 2 if is_master else 1
        assert len(wb["Financials"]._charts) == expected_charts
        assert len(wb["Segments"]._charts) == expected_charts
        assert len(wb["Cash Flow"]._charts) == expected_charts


def test_amzn_cash_flow_prior_fcf_and_financials_kpis_and_ex_fx(tmp_path: Path) -> None:
    amzn, _, rep_amzn, _ = _load_bundles_and_reports()
    amzn_xlsx = write_issuer_workbook(amzn, rep_amzn, tmp_path / "AMZN_Q4_2024.xlsx")
    wb = load_workbook(amzn_xlsx, data_only=False)

    # 1. Verify AMZN Cash Flow prior-period PPE proceeds, Net CapEx, and Derived FCF across all 4 periods
    ws_cf = wb["Cash Flow"]
    proc_r = _find_row_by_label(ws_cf, "Proceeds from Property & Equipment Sales and Incentives")
    net_capex_r = _find_row_by_label(ws_cf, "Net CapEx (Gross CapEx Less PPE Proceeds)")
    fcf_r = _find_row_by_label(ws_cf, "Free Cash Flow — Derived")
    disc_fcf_r = _find_row_by_label(ws_cf, "Disclosed Free cash flow")

    assert ws_cf.cell(row=proc_r, column=6).value == 1235  # Q4 2023 PPE proceeds
    assert ws_cf.cell(row=proc_r, column=9).value == 4596  # FY 2023 PPE proceeds

    assert _eval_excel_cell(ws_cf, f"E{net_capex_r}") == 26052.0
    assert _eval_excel_cell(ws_cf, f"F{net_capex_r}") == 13353.0
    assert _eval_excel_cell(ws_cf, f"H{net_capex_r}") == 77658.0
    assert _eval_excel_cell(ws_cf, f"I{net_capex_r}") == 48133.0

    assert _eval_excel_cell(ws_cf, f"E{fcf_r}") == 19584.0  # Q4 2024 Derived FCF
    assert _eval_excel_cell(ws_cf, f"F{fcf_r}") == 29112.0  # Q4 2023 Derived FCF
    assert _eval_excel_cell(ws_cf, f"H{fcf_r}") == 38219.0  # FY 2024 Derived FCF
    assert _eval_excel_cell(ws_cf, f"I{fcf_r}") == 36813.0  # FY 2023 Derived FCF == Disclosed TTM FCF!
    assert ws_cf.cell(row=disc_fcf_r, column=9).value == 36813
    assert round(_eval_excel_cell(ws_cf, f"J{fcf_r}"), 4) == round((38219 - 36813) / 36813, 4)  # +3.8%

    # 2. Verify AMZN Financials: no duplicate Cost of Sales, positive normalized Tax Provision, Equity-method row,
    #    Ex-FX Operating Income ($21,189M), no TTM cash flow rows, and YoY-only paid units routed to Col H
    ws_fin = wb["Financials"]
    fin_labels = [str(ws_fin.cell(row=r, column=3).value or "") for r in range(5, ws_fin.max_row + 1)]
    assert fin_labels.count("Cost of Sales") == 1
    assert not any(lbl.lower() == "opex: cost of sales" for lbl in fin_labels)
    assert any("Equity-Method Investment Activity, Net of Tax" in lbl for lbl in fin_labels)
    assert not any("trailing twelve months" in lbl.lower() or "-- ttm" in lbl.lower() for lbl in fin_labels)

    tax_r = _find_row_by_label(ws_fin, "Provision for Income Taxes")
    assert ws_fin.cell(row=tax_r, column=5).value == 2325
    assert ws_fin.cell(row=tax_r, column=6).value == 3062
    assert round(_eval_excel_cell(ws_fin, f"H{tax_r}"), 3) == -0.241  # -24.1% Q4 tax decrease
    assert round(_eval_excel_cell(ws_fin, f"K{tax_r}"), 3) == 0.301   # +30.1% FY tax increase

    cc_op_r = _find_row_by_label(ws_fin, "Implied Constant-Currency Operating Income (Derived)")
    assert _eval_excel_cell(ws_fin, f"E{cc_op_r}") == 21189.0

    # Check KPI rows: no TTM scope in 3M Current Quarter, and YoY-only paid units in Col H with blank Cols E-G
    paid_units_found = False
    for r in range(5, ws_fin.max_row + 1):
        lbl = str(ws_fin.cell(row=r, column=3).value or "")
        scope = str(ws_fin.cell(row=r, column=12).value or "")
        assert "TTM" not in scope or ws_fin.cell(row=r, column=5).value is None
        if "paid units" in lbl.lower() and "mix" not in lbl.lower():
            paid_units_found = True
            assert ws_fin.cell(row=r, column=5).value is None
            assert ws_fin.cell(row=r, column=6).value is None
            assert ws_fin.cell(row=r, column=7).value is None
            assert ws_fin.cell(row=r, column=8).value == 0.11
    assert paid_units_found

    # 3. Verify AMZN Segments Constant-Currency Operating Income & Cumulative columns
    ws_seg = wb["Segments"]
    na_r = _find_row_by_label(ws_seg, "North America — Implied Constant-Currency Operating Income")
    intl_r = _find_row_by_label(ws_seg, "International — Implied Constant-Currency Operating Income")
    aws_r = _find_row_by_label(ws_seg, "AWS — Implied Constant-Currency Operating Income")
    tot_cc_r = _find_row_by_label(ws_seg, "Total Consolidated Implied Constant-Currency Operating Income")
    assert _eval_excel_cell(ws_seg, f"I{na_r}") == 9305.0
    assert _eval_excel_cell(ws_seg, f"I{intl_r}") == 1309.0
    assert _eval_excel_cell(ws_seg, f"I{aws_r}") == 10575.0
    assert _eval_excel_cell(ws_seg, f"I{tot_cc_r}") == 21189.0

    # 4. Verify AMZN Guidance Q1 2024 Net Sales benchmark ($143,313M) & derived YoY $M bounds (+$7,687M to +$12,187M)
    ws_g = wb["Guidance"]
    rev_g_r = _find_row_by_label(ws_g, "Net Sales Guidance Range")
    rev_diff_r = _find_row_by_label(ws_g, "Implied Net Sales YoY Dollar Change Range")
    assert ws_g.cell(row=rev_g_r, column=9).value == 143313
    assert _eval_excel_cell(ws_g, f"F{rev_diff_r}") == 7687.0
    assert _eval_excel_cell(ws_g, f"G{rev_diff_r}") == 12187.0


def test_apple_workbook_reconciling_expense_yoy_and_omissions_and_master_shares(tmp_path: Path) -> None:
    amzn, aapl, rep_amzn, rep_aapl = _load_bundles_and_reports()
    aapl_xlsx = write_issuer_workbook(aapl, rep_aapl, tmp_path / "AAPL_FQ3_2024.xlsx")
    master_xlsx = write_master_comp_workbook(
        [amzn, aapl],
        {"AMZN": rep_amzn, "AAPL": rep_aapl},
        tmp_path / "LP_Portfolio_Comp_Master.xlsx",
    )
    wb = load_workbook(aapl_xlsx, data_only=False)

    # 1. Check Segments Note 11 negative-signed R&D deduction yields positive +7.6% YoY growth
    ws_seg = wb["Segments"]
    rd_row = _find_row_by_label(ws_seg, "Reconciling Item: Research and development")
    assert ws_seg.cell(row=rd_row, column=9).value == -8006
    assert ws_seg.cell(row=rd_row, column=10).value == -7442
    assert round(_eval_excel_cell(ws_seg, f"K{rd_row}"), 3) == 0.076  # +7.6%

    bridge_row = _find_row_by_label(ws_seg, "Consolidated Total (Reconciled Segment Bridge)")
    bridge_formula = str(ws_seg.cell(row=bridge_row, column=9).value)
    assert bridge_formula.startswith("=") and "+SUM(" in bridge_formula
    assert _eval_excel_cell(ws_seg, f"I{bridge_row}") == 25352.0
    assert _eval_excel_cell(ws_seg, f"Q{bridge_row}") == 93625.0  # 9M FY24 cumulative bridge!

    # 2. Check Cash Flow leaves 3M Current/Prior Quarter OCF & CapEx blank (None) for Apple and labels 9M BS delta
    ws_cf = wb["Cash Flow"]
    for r in range(5, ws_cf.max_row + 1):
        lbl = str(ws_cf.cell(row=r, column=3).value or "")
        if "Operating Cash Flow (" in lbl or "Gross CapEx (" in lbl:
            assert ws_cf.cell(row=r, column=5).value is None
            assert ws_cf.cell(row=r, column=6).value is None
            assert ws_cf.cell(row=r, column=7).value is None
            assert isinstance(ws_cf.cell(row=r, column=8).value, (int, float))

    cf_scopes = [str(ws_cf.cell(row=r, column=11).value or "") for r in range(5, ws_cf.max_row + 1)]
    assert any("9M Change vs. 2023-09-30" in s for s in cf_scopes)

    # 3. Check AAPL Guidance omits merged placeholder row cleanly
    ws_g = wb["Guidance"]
    g_labels = [str(ws_g.cell(row=r, column=3).value or "") for r in range(5, ws_g.max_row + 1)]
    assert not any("Quantitative Revenue / Operating Income Guidance" in lbl for lbl in g_labels)

    # 4. Check Notes logs omitted fields
    ws_notes = wb["Notes"]
    notes_col_d = [str(ws_notes.cell(row=r, column=4).value or "") for r in range(5, ws_notes.max_row + 1)]
    assert notes_col_d.count("OMITTED") >= 4

    # 5. Check Master workbook normalizes AAPL diluted shares to millions (=thousands / 1000)
    wb_master = load_workbook(master_xlsx, data_only=False)
    ws_mfin = wb_master["Financials"]
    amzn_dil_r = _find_row_by_label(ws_mfin, "Weighted-Average Diluted Shares (millions)", ticker="AMZN")
    aapl_dil_r = _find_row_by_label(ws_mfin, "Weighted-Average Diluted Shares (millions)", ticker="AAPL")
    assert ws_mfin.cell(row=amzn_dil_r, column=4).value == "millions"
    assert ws_mfin.cell(row=aapl_dil_r, column=4).value == "millions"
    assert round(_eval_excel_cell(ws_mfin, f"E{aapl_dil_r}"), 3) == 15348.175
