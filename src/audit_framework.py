"""Two-layer Validation & Auto-Remediation Framework (`uv run python -m src.audit_framework`).

Identifies and fixes financial workbook and extraction bundle defects against the four reporting rules:
  1. Clarity and consistency across periods (arithmetic tie-outs, sign conventions, period scopes, units).
  2. YoY-change-only disclosures (include both `%` in YoY column and actual value when derivable).
  3. Fact-only reporting (strip promotional superlatives, SEC safe-harbor boilerplate, and pipeline telemetry).
  4. Missing vs. disclosed source data hygiene (clean omission of missing data; zero drops of disclosed lines).

Provides:
  - `ExcelSheetEvaluator`: Pure-Python evaluator for live Excel formulas (`IF`, `OR`, `AND`, `ISBLANK`,
    `ISNUMBER`, `IFERROR`, `SUM`, `AVERAGE`, `ABS`, `ROUND`, cell ranges, comparisons, arithmetic).
  - `audit_and_fix_bundle(...)`: Pre-render `DocumentExtractionBundle` validator and auto-normalizer.
  - `audit_workbook(...)`: Post-render `.xlsx` formula/structure/text auditor with optional in-place `--fix`.
"""

from __future__ import annotations

import argparse
import ast
import copy
import json
import os
import re
from decimal import Decimal
from pathlib import Path
from typing import Any, Literal

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict
from rich.console import Console
from rich.table import Table

from schemas import CitedHighlight, CitedNumber, CitedText, DocumentExtractionBundle

console = Console()

IssueSeverity = Literal["ERROR", "WARNING"]
BriefRuleNumber = Literal[1, 2, 3, 4]

FACTUAL_SUBTITLE = (
    "Amounts in USD millions except per-share amounts and share counts as labeled. "
    "Blue = source literal; Black = formula."
)

# Rule 3 lexical patterns: promotional superlatives, safe-harbor boilerplate, and pipeline telemetry
SUPERLATIVE_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"\bfastest speeds? ever\b", re.IGNORECASE), "fastest speeds ever"),
    (re.compile(r"\brecord-breaking\b", re.IGNORECASE), "record-breaking"),
    (re.compile(r"\blargest ever\b", re.IGNORECASE), "largest ever"),
    (re.compile(r"\bbiggest\b[^.]{0,40}\bin over a decade\b", re.IGNORECASE), "biggest ... in over a decade"),
    (re.compile(r"\bworld['’]s largest\b", re.IGNORECASE), "world's largest"),
    (re.compile(r"\bmost-watched\b[^.]{0,30}\bever\b", re.IGNORECASE), "most-watched ... ever"),
    (re.compile(r"\bplethora of\b", re.IGNORECASE), "plethora of"),
)

SAFE_HARBOR_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (
        re.compile(r"forward-looking statements[^.]{0,80}(uncertainty|risks and uncertainties)", re.IGNORECASE),
        "SEC safe-harbor disclaimer",
    ),
    (
        re.compile(r"actual results[^.]{0,40}could differ", re.IGNORECASE),
        "SEC forward-looking risk boilerplate",
    ),
    (
        re.compile(r"potential risks include outcomes of claims,\s*litigation", re.IGNORECASE),
        "Generic risk-factor boilerplate",
    ),
    (
        re.compile(r"historically experienced higher net sales in its first quarter", re.IGNORECASE),
        "Generic seasonality boilerplate",
    ),
    (
        re.compile(r"macroeconomic conditions,\s*including inflation,\s*interest rates", re.IGNORECASE),
        "Generic macroeconomic boilerplate",
    ),
    (
        re.compile(r"believes\s+(?:,\s*in general,\s*)?gross margins will be subject to volatility", re.IGNORECASE),
        "Subjective management belief boilerplate",
    ),
)

EDITORIAL_TELEMETRY_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"\bReducto\b", re.IGNORECASE), "Vendor/pipeline branding"),
    (re.compile(r"\bZero-Hallucination\b", re.IGNORECASE), "Editorial pipeline slogan"),
    (re.compile(r"\bnever fabricates?\b", re.IGNORECASE), "Editorial pipeline commentary"),
    (re.compile(r"\bconfirming zero column drift\b", re.IGNORECASE), "Editorial validation commentary"),
    (re.compile(r"\b3-way revenue tie-out confirmed\b", re.IGNORECASE), "Editorial validation commentary"),
    (re.compile(r"\bjob_id=[0-9a-f-]{8,}", re.IGNORECASE), "Internal API job ID telemetry"),
    (re.compile(r"\b\d+(?:\.\d+)?\s+credits\b", re.IGNORECASE), "Internal API credit telemetry"),
)

# Advisory (WARNING) Rule 3 patterns: softer marketing claims and pipeline metadata in LP-facing cells
MARKETING_CLAIM_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"\bultra-low\b", re.IGNORECASE), "ultra-low"),
    (re.compile(r"\d+(?:-\d+)?% better price-performance", re.IGNORECASE), "X% better price-performance"),
    (re.compile(r"\bcompare favorably\b", re.IGNORECASE), "compare favorably"),
    (re.compile(r"\blowest-priced\b", re.IGNORECASE), "lowest-priced"),
    (re.compile(r"\bmost successful\b", re.IGNORECASE), "most successful"),
    (re.compile(r"\bbest-in-class\b|\bindustry-leading\b", re.IGNORECASE), "best-in-class / industry-leading"),
)

PIPELINE_METADATA_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"\bSHA-256\b", re.IGNORECASE), "SHA-256 file hash"),
    (re.compile(r"\bColumn Order:", re.IGNORECASE), "Column Order parser metadata"),
    (re.compile(r"\bstatement figure used\b", re.IGNORECASE), "'statement figure used' methodology prose"),
    (re.compile(r"\byielding ~", re.IGNORECASE), "'yielding ~' approximation prose"),
    (re.compile(r"jobid://", re.IGNORECASE), "Internal job URI"),
)

ADVISORY_TEXT_RULE_IDS = frozenset({"R3_MARKETING_CLAIM", "R3_PIPELINE_METADATA", "R3_EDITORIAL_TELEMETRY"})

SUPERLATIVE_FACT_REWRITES: tuple[tuple[re.Pattern[str], str], ...] = (
    (
        re.compile(
            r"Amazon had the biggest Q4 for Kindle device sales in over a decade,\s*"
            r"with a new lineup of Kindles driving a 30% year-over-year increase in devices sold\.?",
            re.IGNORECASE,
        ),
        "Kindle device unit sales increased 30% year-over-year in Q4 2024 following the release of a new Kindle lineup.",
    ),
    (
        re.compile(
            r"Project Rainier is a collaboration with Anthropic using hundreds of thousands of Trainium2 chips "
            r"to build the world['’]s largest AI compute cluster\.?",
            re.IGNORECASE,
        ),
        "Project Rainier is an AWS collaboration with Anthropic using hundreds of thousands of Trainium2 chips to build an AI compute cluster.",
    ),
)


class AuditIssue(BaseModel):
    """Single rule violation detected in an extraction bundle or rendered Excel workbook."""

    model_config = ConfigDict(extra="ignore")

    rule_id: str
    brief_rule: BriefRuleNumber
    severity: IssueSeverity
    target: Literal["bundle", "workbook"]
    workbook_name: str | None = None
    location: str
    message: str
    actual_value: str | None = None
    expected_value: str | None = None
    auto_fixed: bool = False
    fix_action: str | None = None


class WorkbookAuditReport(BaseModel):
    """Complete validation & remediation report for a single `.xlsx` workbook."""

    model_config = ConfigDict(extra="ignore")

    workbook_path: str
    issues: list[AuditIssue]
    published: bool = True
    quarantined_path: str | None = None

    @property
    def error_count(self) -> int:
        return sum(1 for i in self.issues if i.severity == "ERROR" and not i.auto_fixed)

    @property
    def warning_count(self) -> int:
        return sum(1 for i in self.issues if i.severity == "WARNING" and not i.auto_fixed)

    @property
    def fixed_count(self) -> int:
        return sum(1 for i in self.issues if i.auto_fixed)


class BundleGateError(RuntimeError):
    """Raised when Gate 1 (pre-render bundle & accounting validation) blocks rendering."""

    def __init__(
        self,
        message: str,
        *,
        ticker: str,
        bundle_issues: list[AuditIssue],
        fail_count: int,
        quarantined_path: Path,
    ) -> None:
        super().__init__(message)
        self.ticker = ticker
        self.bundle_issues = bundle_issues
        self.fail_count = fail_count
        self.quarantined_path = quarantined_path


class WorkbookValidationError(RuntimeError):
    """Raised when Gate 2 (pre-publish workbook validation) blocks publishing to `out/`."""

    def __init__(self, message: str, *, report: WorkbookAuditReport, quarantined_path: Path) -> None:
        super().__init__(message)
        self.report = report
        self.quarantined_path = quarantined_path


# ---------------------------------------------------------------------------
# Pure-Python Excel Formula Evaluator (`openpyxl` `data_only=False`)
# ---------------------------------------------------------------------------

CELL_REF_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")
CROSS_SHEET_CELL_REF_RE = re.compile(r"^(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]{1,3})\$?(\d+)$")
CROSS_SHEET_RANGE_PREFIX_RE = re.compile(r"^(?:'([^']+)'|([A-Za-z0-9_]+))!(.+)$")

EXPECTED_BI_FEED_HEADERS: tuple[str, ...] = (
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
VALID_BI_AUDIT_STATES = frozenset({"PASS", "DERIVED", "EXPLAINED", "FAIL"})


def _split_top_level_args(arg_str: str) -> list[str]:
    args: list[str] = []
    depth = 0
    in_str = False
    in_sq = False
    cur: list[str] = []
    i = 0
    while i < len(arg_str):
        ch = arg_str[i]
        if ch == '"' and not in_sq:
            if in_str and i + 1 < len(arg_str) and arg_str[i + 1] == '"':
                cur.append('""')
                i += 2
                continue
            in_str = not in_str
            cur.append(ch)
        elif ch == "'" and not in_str:
            if in_sq and i + 1 < len(arg_str) and arg_str[i + 1] == "'":
                cur.append("''")
                i += 2
                continue
            in_sq = not in_sq
            cur.append(ch)
        elif not in_str and not in_sq:
            if ch == "(":
                depth += 1
                cur.append(ch)
            elif ch == ")":
                depth -= 1
                cur.append(ch)
            elif ch == "," and depth == 0:
                args.append("".join(cur).strip())
                cur = []
            else:
                cur.append(ch)
        else:
            cur.append(ch)
        i += 1
    tail = "".join(cur).strip()
    if tail or arg_str.strip().endswith(","):
        args.append(tail)
    return args


def _find_top_level_operator(expr: str, ops: tuple[str, ...]) -> tuple[int, str] | None:
    """Find rightmost (for left-associative arithmetic) or first top-level comparison operator."""
    depth = 0
    in_str = False
    in_sq = False
    i = 0
    matches: list[tuple[int, str]] = []
    while i < len(expr):
        ch = expr[i]
        if ch == '"' and not in_sq:
            in_str = not in_str
            i += 1
            continue
        if ch == "'" and not in_str:
            if in_sq and i + 1 < len(expr) and expr[i + 1] == "'":
                i += 2
                continue
            in_sq = not in_sq
            i += 1
            continue
        if not in_str and not in_sq:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif depth == 0:
                for op in ops:
                    if expr.startswith(op, i):
                        # Ignore unary +/- at start or immediately after another operator
                        if op in ("+", "-"):
                            prev = expr[:i].rstrip()
                            if not prev or prev[-1] in ("+", "-", "*", "/", "=", "<", ">", ","):
                                continue
                        matches.append((i, op))
                        i += len(op) - 1
                        break
        i += 1
    return matches[-1] if matches else None


class ExcelSheetEvaluator:
    """Evaluates live Excel formulas on an `openpyxl` Worksheet in pure Python (including cross-sheet refs)."""

    def __init__(
        self,
        ws: Worksheet,
        *,
        peer_evaluators: dict[str, ExcelSheetEvaluator] | None = None,
        shared_visiting: set[tuple[str, str]] | None = None,
    ) -> None:
        self.ws = ws
        self._cache: dict[str, Any] = {}
        self._peers: dict[str, ExcelSheetEvaluator] = (
            peer_evaluators if peer_evaluators is not None else {ws.title: self}
        )
        self._visiting_global: set[tuple[str, str]] = (
            shared_visiting if shared_visiting is not None else set()
        )

    def eval_cell(self, coord: str) -> Any:
        norm = coord.replace("$", "").upper()
        if norm in self._cache:
            return self._cache[norm]
        visit_key = (self.ws.title, norm)
        if visit_key in self._visiting_global:
            return "#REF!"
        self._visiting_global.add(visit_key)
        try:
            raw = self.ws[norm].value
            if isinstance(raw, str) and raw.startswith("="):
                res = self.eval_expr(raw[1:].strip())
            else:
                res = raw
            self._cache[norm] = res
            return res
        finally:
            self._visiting_global.discard(visit_key)

    def eval_cross_sheet_ref(self, sheet_name: str, coord: str) -> Any:
        peer = self._peers.get(sheet_name)
        if peer is None:
            return "#REF!"
        return peer.eval_cell(coord)

    def _expand_range(self, rng: str) -> list[Any]:
        target_eval: ExcelSheetEvaluator = self
        clean_rng = rng.strip()
        m_prefix = CROSS_SHEET_RANGE_PREFIX_RE.match(clean_rng)
        if m_prefix:
            target_sheet = (m_prefix.group(1) or m_prefix.group(2) or "").replace("''", "'")
            peer = self._peers.get(target_sheet)
            if peer is None:
                return ["#REF!"]
            target_eval = peer
            clean_rng = m_prefix.group(3)
        left_s, right_s = clean_rng.split(":", 1)
        m1 = CELL_REF_RE.match(left_s.strip())
        m2 = CELL_REF_RE.match(right_s.strip())
        if not m1 or not m2:
            return []
        c1, r1 = column_index_from_string(m1.group(1)), int(m1.group(2))
        c2, r2 = column_index_from_string(m2.group(1)), int(m2.group(2))
        vals: list[Any] = []
        for r in range(min(r1, r2), max(r1, r2) + 1):
            for c in range(min(c1, c2), max(c1, c2) + 1):
                vals.append(target_eval.eval_cell(f"{get_column_letter(c)}{r}"))
        return vals

    def eval_expr(self, expr: str) -> Any:
        s = expr.strip()
        if not s:
            return None

        # Strip outer matching parentheses
        while s.startswith("(") and s.endswith(")"):
            depth = 0
            in_str = False
            wraps_all = True
            for idx, ch in enumerate(s):
                if ch == '"':
                    in_str = not in_str
                elif not in_str:
                    if ch == "(":
                        depth += 1
                    elif ch == ")":
                        depth -= 1
                        if depth == 0 and idx < len(s) - 1:
                            wraps_all = False
                            break
            if wraps_all and depth == 0:
                s = s[1:-1].strip()
            else:
                break

        # String literal
        if len(s) >= 2 and s.startswith('"') and s.endswith('"') and '"' not in s[1:-1].replace('""', ""):
            return s[1:-1].replace('""', '"')

        # Numeric literal
        try:
            if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
                return float(s) if "." in s else int(s)
        except ValueError:
            pass

        # Comparison operators
        cmp_hit = _find_top_level_operator(s, ("<>", "<=", ">=", "=", "<", ">"))
        if cmp_hit is not None:
            pos, op = cmp_hit
            lhs = self.eval_expr(s[:pos])
            rhs = self.eval_expr(s[pos + len(op) :])
            lhs_n = 0.0 if lhs in (None, "") and isinstance(rhs, (int, float)) else lhs
            rhs_n = 0.0 if rhs in (None, "") and isinstance(lhs, (int, float)) else rhs
            try:
                if op == "=":
                    return lhs_n == rhs_n
                if op == "<>":
                    return lhs_n != rhs_n
                if op == "<":
                    return float(lhs_n) < float(rhs_n)
                if op == "<=":
                    return float(lhs_n) <= float(rhs_n)
                if op == ">":
                    return float(lhs_n) > float(rhs_n)
                if op == ">=":
                    return float(lhs_n) >= float(rhs_n)
            except (TypeError, ValueError):
                return False

        # Addition / subtraction
        add_hit = _find_top_level_operator(s, ("+", "-"))
        if add_hit is not None:
            pos, op = add_hit
            lhs = self.eval_expr(s[:pos])
            rhs = self.eval_expr(s[pos + 1 :])
            try:
                lv = 0.0 if lhs is None else float(lhs)
                rv = 0.0 if rhs is None else float(rhs)
                return lv + rv if op == "+" else lv - rv
            except (TypeError, ValueError):
                return "#VALUE!"

        # Multiplication / division
        mul_hit = _find_top_level_operator(s, ("*", "/"))
        if mul_hit is not None:
            pos, op = mul_hit
            lhs = self.eval_expr(s[:pos])
            rhs = self.eval_expr(s[pos + 1 :])
            try:
                lv = 0.0 if lhs is None else float(lhs)
                rv = 0.0 if rhs is None else float(rhs)
                if op == "*":
                    return lv * rv
                if rv == 0.0:
                    return "#DIV/0!"
                return lv / rv
            except (TypeError, ValueError):
                return "#VALUE!"

        # Unary minus / plus
        if s.startswith("-"):
            inner = self.eval_expr(s[1:])
            return -float(inner) if isinstance(inner, (int, float)) else "#VALUE!"
        if s.startswith("+"):
            return self.eval_expr(s[1:])

        # Function call
        fn_match = re.match(r"^([A-Z0-9_]+)\((.*)\)$", s, re.IGNORECASE | re.DOTALL)
        if fn_match:
            fn_name = fn_match.group(1).upper()
            raw_args = _split_top_level_args(fn_match.group(2))
            return self._eval_function(fn_name, raw_args)

        # Cross-sheet cell reference (e.g., Financials!E8 or 'Cash Flow'!H26)
        m_cs = CROSS_SHEET_CELL_REF_RE.match(s)
        if m_cs:
            target_sheet = (m_cs.group(1) or m_cs.group(2) or "").replace("''", "'")
            target_coord = f"{m_cs.group(3).upper()}{m_cs.group(4)}"
            return self.eval_cross_sheet_ref(target_sheet, target_coord)

        # Single cell reference
        if CELL_REF_RE.match(s.upper()):
            return self.eval_cell(s)

        # Fallback safe literal
        try:
            return ast.literal_eval(s)
        except Exception:
            return s

    def _eval_function(self, fn_name: str, raw_args: list[str]) -> Any:
        if fn_name == "ISBLANK":
            if not raw_args:
                return True
            val = self.eval_expr(raw_args[0])
            return val is None or val == ""

        if fn_name == "ISNUMBER":
            if not raw_args:
                return False
            val = self.eval_expr(raw_args[0])
            return isinstance(val, (int, float)) and not isinstance(val, bool)

        if fn_name == "OR":
            return any(bool(self.eval_expr(a)) for a in raw_args)

        if fn_name == "AND":
            return all(bool(self.eval_expr(a)) for a in raw_args)

        if fn_name == "IF":
            cond = bool(self.eval_expr(raw_args[0])) if raw_args else False
            if cond:
                return self.eval_expr(raw_args[1]) if len(raw_args) > 1 else True
            return self.eval_expr(raw_args[2]) if len(raw_args) > 2 else False

        if fn_name == "IFERROR":
            val = self.eval_expr(raw_args[0]) if raw_args else "#VALUE!"
            if isinstance(val, str) and val.startswith("#"):
                return self.eval_expr(raw_args[1]) if len(raw_args) > 1 else ""
            return val

        if fn_name in ("SUM", "AVERAGE", "COUNT", "MIN", "MAX"):
            nums: list[float] = []
            for a in raw_args:
                if ":" in a and " " not in a:
                    items = self._expand_range(a)
                else:
                    items = [self.eval_expr(a)]
                for it in items:
                    if isinstance(it, (int, float)) and not isinstance(it, bool):
                        nums.append(float(it))
            if fn_name == "SUM":
                return sum(nums)
            if fn_name == "COUNT":
                return len(nums)
            if fn_name == "MIN":
                return min(nums) if nums else 0.0
            if fn_name == "MAX":
                return max(nums) if nums else 0.0
            return (sum(nums) / len(nums)) if nums else "#DIV/0!"

        if fn_name == "ABS":
            val = self.eval_expr(raw_args[0]) if raw_args else 0.0
            return abs(float(val)) if isinstance(val, (int, float)) else "#VALUE!"

        if fn_name == "ROUND":
            val = self.eval_expr(raw_args[0]) if raw_args else 0.0
            digits = int(self.eval_expr(raw_args[1])) if len(raw_args) > 1 else 0
            return round(float(val), digits) if isinstance(val, (int, float)) else "#VALUE!"

        return f"#NAME?({fn_name})"


# ---------------------------------------------------------------------------
# Layer 1: Pre-Render Extraction Bundle Auditor & Auto-Normalizer
# ---------------------------------------------------------------------------


def _scan_text_violations(text: str, *, include_advisory: bool = False) -> list[tuple[str, str, str]]:
    """Return `(rule_id, category, matched_phrase)` for prohibited superlatives, boilerplate, or telemetry.

    `include_advisory=True` also returns softer marketing-claim and pipeline-metadata hits (WARNING-level,
    workbook-only, never auto-rewritten).
    """
    hits: list[tuple[str, str, str]] = []
    if include_advisory:
        for pat, label in MARKETING_CLAIM_PATTERNS:
            if pat.search(text):
                hits.append(("R3_MARKETING_CLAIM", "Marketing / vendor performance claim", label))
        for pat, label in PIPELINE_METADATA_PATTERNS:
            if pat.search(text):
                hits.append(("R3_PIPELINE_METADATA", "Pipeline metadata / methodology prose", label))
    for pat, label in SUPERLATIVE_PATTERNS:
        if pat.search(text):
            hits.append(("R3_PROMOTIONAL_SUPERLATIVE", "Promotional superlative", label))
    for pat, label in SAFE_HARBOR_PATTERNS:
        if pat.search(text):
            hits.append(("R3_SAFE_HARBOR_BOILERPLATE", "Boilerplate/non-factual prose", label))
    for pat, label in EDITORIAL_TELEMETRY_PATTERNS:
        if pat.search(text):
            hits.append(("R3_EDITORIAL_TELEMETRY", "Pipeline/vendor commentary", label))
    return hits


def _sanitize_highlight_text(text: str) -> str | None:
    """Rewrite quantified superlative sentences to neutral facts; return None for pure PR/boilerplate."""
    cleaned = text.strip()
    if not cleaned:
        return None
    for pat, _ in SAFE_HARBOR_PATTERNS:
        if pat.search(cleaned):
            return None
    for pat, replacement in SUPERLATIVE_FACT_REWRITES:
        if pat.search(cleaned):
            cleaned = pat.sub(replacement, cleaned)
    # Drop remaining unquantified promotional superlative bullets
    for pat, _ in SUPERLATIVE_PATTERNS:
        if pat.search(cleaned):
            return None
    return cleaned


def audit_and_fix_bundle(
    bundle: DocumentExtractionBundle,
    *,
    fix: bool = True,
    pdf_path: Path | None = None,
) -> tuple[DocumentExtractionBundle, list[AuditIssue]]:
    """Validate a `DocumentExtractionBundle` against Rules 1–4 (and optional source PDF) and auto-remediate defects."""
    b = copy.deepcopy(bundle) if fix else bundle
    tkr = b.classification.ticker.upper()
    issues: list[AuditIssue] = []

    # 1. Duplicate Cost of Sales inside `opex_breakdown` when `cost_of_sales_total` is populated
    for period_attr, period_obj in (
        ("current_quarter", b.financials.current_quarter),
        ("prior_year_quarter", b.financials.prior_year_quarter),
        ("cumulative_period", b.financials.cumulative_period),
        ("prior_year_cumulative", b.financials.prior_year_cumulative),
    ):
        if period_obj is None:
            continue
        if period_obj.cost_of_sales_total.value is not None:
            cos_dups = [x for x in period_obj.opex_breakdown if x.line_label.strip().lower() == "cost of sales"]
            if cos_dups and period_attr == "current_quarter":
                issues.append(
                    AuditIssue(
                        rule_id="R1_DUPLICATE_LINE_ITEM",
                        brief_rule=1,
                        severity="WARNING",
                        target="bundle",
                        location=f"{tkr}.financials.{period_attr}.opex_breakdown[Cost of sales]",
                        message="Cost of sales is present both in `cost_of_sales_total` and `opex_breakdown`.",
                        actual_value=str(cos_dups[0].amount.value),
                        expected_value="Render Cost of Sales once on Financials sheet",
                        auto_fixed=fix,
                        fix_action="Excel writer deduplicates `Cost of sales` when rendering `opex_breakdown`." if fix else None,
                    )
                )

        # 2. Tax provision sign normalization: if Pre-Tax > Net Income and Tax < 0, tax is an expense printed in parens
        pretax = period_obj.pretax_income.value
        tax = period_obj.income_tax_provision.value
        eq_m = period_obj.equity_method_investment_net.value or Decimal("0")
        net_inc = period_obj.net_income.value
        if pretax is not None and tax is not None and net_inc is not None:
            if tax < 0 and abs((pretax + tax + eq_m) - net_inc) <= Decimal("2"):
                issues.append(
                    AuditIssue(
                        rule_id="R1_EXPENSE_SIGN_INVERSION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.financials.{period_attr}.income_tax_provision",
                        message="Tax provision expense stored as negative number, causing YoY % sign inversion and cross-issuer inconsistency.",
                        actual_value=str(tax),
                        expected_value=str(abs(tax)),
                        auto_fixed=fix,
                        fix_action="Normalized tax provision expense to positive magnitude." if fix else None,
                    )
                )
                if fix:
                    period_obj.income_tax_provision.value = abs(tax)

    # 3. Check Cash Flow prior PPE proceeds completeness when current PPE proceeds exist
    cf = b.cash_flow
    prior_cum_proc = getattr(cf, "cum_prior_ppe_sales_and_incentives_proceeds", CitedNumber()).value
    if cf.cum_ppe_sales_and_incentives_proceeds.value is not None and prior_cum_proc is None:
        # Check if algebraically recoverable from disclosed prior TTM FCF variant!
        recovered_prior_proc: Decimal | None = None
        if (
            cf.free_cash_flow_variants
            and cf.free_cash_flow_variants[0].prior_value.value is not None
            and cf.cum_prior_operating_cash_flow.value is not None
            and cf.cum_prior_gross_capex_ppe_purchases.value is not None
        ):
            implied_net_capex = cf.cum_prior_operating_cash_flow.value - cf.free_cash_flow_variants[0].prior_value.value
            cand = cf.cum_prior_gross_capex_ppe_purchases.value - implied_net_capex
            if cand >= 0:
                recovered_prior_proc = cand

        can_fix = bool(fix and recovered_prior_proc is not None and hasattr(cf, "cum_prior_ppe_sales_and_incentives_proceeds"))
        issues.append(
            AuditIssue(
                rule_id="R1_FCF_PRIOR_MISMATCH",
                brief_rule=1,
                severity="ERROR",
                target="bundle",
                location=f"{tkr}.cash_flow.cum_prior_ppe_sales_and_incentives_proceeds",
                message="Current cumulative PPE proceeds extracted, but prior cumulative PPE proceeds is missing, distorting prior Net CapEx and Derived FCF.",
                actual_value="None",
                expected_value=str(recovered_prior_proc) if recovered_prior_proc is not None else "Disclosed prior PPE proceeds",
                auto_fixed=can_fix,
                fix_action=(
                    f"Recovered prior cumulative PPE proceeds ({recovered_prior_proc}) from disclosed prior TTM FCF identity."
                    if can_fix
                    else None
                ),
            )
        )
        if can_fix and recovered_prior_proc is not None:
            cf.cum_prior_ppe_sales_and_incentives_proceeds = CitedNumber(
                value=recovered_prior_proc,
                raw_text=str(recovered_prior_proc),
                page=cf.cum_ppe_sales_and_incentives_proceeds.page,
            )

    # 4. Operational KPI period scope & YoY-only classification audit
    kept_kpis = []
    for idx, kpi in enumerate(b.financials.operational_kpis):
        name_lower = kpi.metric_name.lower()
        is_ttm = "ttm" in name_lower or "trailing twelve months" in name_lower
        is_yoy_only = (
            ("y/y growth" in name_lower or "yoy growth" in name_lower or "y/y % change" in name_lower)
            and kpi.unit == "percent"
        )
        cur_scope = getattr(kpi, "period_scope", "Q_3M")
        cur_kind = getattr(kpi, "metric_kind", "level")

        if is_ttm and ("free cash flow" in name_lower or "operating cash flow" in name_lower):
            issues.append(
                AuditIssue(
                    rule_id="R1_PERIOD_SCOPE_MISMATCH",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.operational_kpis[{idx}]({kpi.metric_name})",
                    message="12-month TTM cash flow metric placed in Financials quarterly KPI block with quarterly label.",
                    actual_value=f"period_label={kpi.period_label}, scope={cur_scope}",
                    expected_value="Report TTM cash flows on Cash Flow sheet under 12M/TTM scope only",
                    auto_fixed=fix,
                    fix_action="Removed duplicate TTM cash-flow KPI from Financials quarterly block." if fix else None,
                )
            )
            if fix:
                continue

        if is_yoy_only and (cur_kind != "yoy_growth_only" or kpi.value.value is not None and kpi.yoy_pct_disclosed.value is None):
            issues.append(
                AuditIssue(
                    rule_id="R2_YOY_ONLY_MISPLACED",
                    brief_rule=2,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.operational_kpis[{idx}]({kpi.metric_name})",
                    message="YoY-only % KPI stored in `value` (`Current Quarter`) instead of `yoy_pct_disclosed` (`YoY Change (%)`).",
                    actual_value=f"value={kpi.value.value}, yoy_pct_disclosed={kpi.yoy_pct_disclosed.value}",
                    expected_value="metric_kind='yoy_growth_only' with % in yoy_pct_disclosed and value=None",
                    auto_fixed=fix,
                    fix_action="Moved YoY % into `yoy_pct_disclosed`, cleared level `value`, and set `metric_kind='yoy_growth_only'`." if fix else None,
                )
            )
            if fix:
                if kpi.yoy_pct_disclosed.value is None and kpi.value.value is not None:
                    kpi.yoy_pct_disclosed = copy.deepcopy(kpi.value)
                kpi.value = CitedNumber()
                if hasattr(kpi, "metric_kind"):
                    kpi.metric_kind = "yoy_growth_only"
        kept_kpis.append(kpi)

    if fix:
        b.financials.operational_kpis = kept_kpis

    # 5. Rule 3: Qualitative highlights & Guidance outlook narrative/superlative/boilerplate filter
    cleaned_highlights: list[CitedHighlight] = []
    for idx, hl in enumerate(b.financials.qualitative_highlights):
        txt = hl.summary.value or ""
        hits = _scan_text_violations(txt)
        if hits:
            sanitized = _sanitize_highlight_text(txt)
            for r_id, cat, phrase in hits:
                issues.append(
                    AuditIssue(
                        rule_id=r_id,
                        brief_rule=3,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.financials.qualitative_highlights[{idx}]",
                        message=f"{cat} detected in highlight: '{phrase}'.",
                        actual_value=txt,
                        expected_value=sanitized or "Omit unquantified promotional/boilerplate prose",
                        auto_fixed=fix,
                        fix_action=(
                            f"Rewrote to neutral fact: '{sanitized}'"
                            if (fix and sanitized)
                            else ("Removed non-factual promotional highlight." if fix else None)
                        ),
                    )
                )
            if fix:
                if sanitized:
                    hl.summary.value = sanitized
                    cleaned_highlights.append(hl)
                continue
        cleaned_highlights.append(hl)
    if fix:
        b.financials.qualitative_highlights = cleaned_highlights

    cleaned_risks: list[CitedHighlight] = []
    for idx, item in enumerate(b.guidance.qualitative_outlook_and_risks):
        txt = item.summary.value or ""
        hits = _scan_text_violations(txt)
        if hits:
            sanitized = _sanitize_highlight_text(txt)
            for r_id, cat, phrase in hits:
                issues.append(
                    AuditIssue(
                        rule_id=r_id,
                        brief_rule=3,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.guidance.qualitative_outlook_and_risks[{idx}]",
                        message=f"{cat} detected in Guidance tab: '{phrase}'.",
                        actual_value=txt[:140],
                        expected_value="Strictly factual guidance/contingency item (no safe-harbor boilerplate)",
                        auto_fixed=fix,
                        fix_action="Removed generic safe-harbor/boilerplate paragraph." if fix else None,
                    )
                )
            if fix:
                if sanitized:
                    item.summary.value = sanitized
                    cleaned_risks.append(item)
                continue
        cleaned_risks.append(item)
    if fix:
        b.guidance.qualitative_outlook_and_risks = cleaned_risks

    # 6. Provenance, bounding-box, confidence, and domain/ratio bounds checks
    _audit_bundle_bounds_and_provenance(b, tkr, issues)

    # 7. Source-PDF citation-page & disclosure-coverage checks (when `pdf_path` is provided)
    if pdf_path is not None and pdf_path.is_file():
        try:
            src = SourceDocument(tkr, pdf_path)
        except Exception:  # noqa: BLE001 - unreadable PDF should not crash bundle checks
            src = None
        if src is not None:
            _audit_bundle_against_source_pdf(b, src, tkr, issues, fix=fix)

    return b, issues


def _audit_bundle_bounds_and_provenance(
    b: DocumentExtractionBundle,
    tkr: str,
    issues: list[AuditIssue],
) -> None:
    """Verify PDF citation provenance bounds and core financial domain bounds on an extraction bundle."""
    num_pages = b.provenance.num_pages

    def _walk_provenance(node: Any, path: str) -> None:
        if isinstance(node, (CitedNumber, CitedText)):
            if node.page is not None and num_pages > 0 and not (1 <= node.page <= num_pages):
                issues.append(
                    AuditIssue(
                        rule_id="R1_PROVENANCE_BOUNDS",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{path}.page",
                        message=f"Cited PDF page {node.page} is outside valid document page range [1, {num_pages}].",
                        actual_value=str(node.page),
                        expected_value=f"1 <= page <= {num_pages}",
                    )
                )
            if node.bbox is not None:
                left, top, width, height = node.bbox
                if not (
                    -0.02 <= left <= 1.02
                    and -0.02 <= top <= 1.02
                    and 0.0 < width <= 1.05
                    and 0.0 < height <= 1.05
                    and left + width <= 1.05
                    and top + height <= 1.05
                ):
                    issues.append(
                        AuditIssue(
                            rule_id="R1_PROVENANCE_BOUNDS",
                            brief_rule=1,
                            severity="ERROR",
                            target="bundle",
                            location=f"{path}.bbox",
                            message=f"Normalized bounding box {node.bbox} violates [0.0, 1.0] coordinate bounds.",
                            actual_value=str(node.bbox),
                            expected_value="left, top in [0, 1]; width, height > 0; right, bottom <= 1.0",
                        )
                    )
            if node.numerical_confidence is not None and not (0.0 <= float(node.numerical_confidence) <= 1.0):
                issues.append(
                    AuditIssue(
                        rule_id="R1_PROVENANCE_BOUNDS",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{path}.numerical_confidence",
                        message=f"Numerical confidence {node.numerical_confidence} is outside [0.0, 1.0].",
                        actual_value=str(node.numerical_confidence),
                        expected_value="0.0 <= numerical_confidence <= 1.0",
                    )
                )
            return

        if isinstance(node, BaseModel):
            for field_name in type(node).model_fields:
                _walk_provenance(getattr(node, field_name), f"{path}.{field_name}")
        elif isinstance(node, list):
            for idx, item in enumerate(node):
                _walk_provenance(item, f"{path}[{idx}]")

    _walk_provenance(b, tkr)

    # Quantitative guidance range ordering bounds (Low <= High)
    if b.guidance.has_quantitative_guidance:
        for field_label, low_cn, high_cn in (
            ("revenue_guidance", b.guidance.revenue_guidance_low, b.guidance.revenue_guidance_high),
            ("revenue_yoy_pct", b.guidance.revenue_yoy_pct_low, b.guidance.revenue_yoy_pct_high),
            (
                "operating_income_guidance",
                b.guidance.operating_income_guidance_low,
                b.guidance.operating_income_guidance_high,
            ),
        ):
            if low_cn.value is not None and high_cn.value is not None and low_cn.value > high_cn.value:
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.guidance.{field_label}",
                        message=f"Guidance low bound ({low_cn.value}) exceeds high bound ({high_cn.value}).",
                        actual_value=f"low={low_cn.value}, high={high_cn.value}",
                        expected_value="low <= high",
                    )
                )

    # Share count positivity & dilution ordering bounds (Diluted >= Basic when Net Income > 0)
    for period_attr, period_obj in (
        ("current_quarter", b.financials.current_quarter),
        ("prior_year_quarter", b.financials.prior_year_quarter),
        ("cumulative_period", b.financials.cumulative_period),
        ("prior_year_cumulative", b.financials.prior_year_cumulative),
    ):
        if period_obj is None:
            continue
        bs = period_obj.weighted_avg_shares_basic.value
        ds = period_obj.weighted_avg_shares_diluted.value
        ni = period_obj.net_income.value
        for s_name, s_val in (("weighted_avg_shares_basic", bs), ("weighted_avg_shares_diluted", ds)):
            if s_val is not None and s_val <= 0:
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.financials.{period_attr}.{s_name}",
                        message=f"Share count ({s_val}) must be strictly positive.",
                        actual_value=str(s_val),
                        expected_value="> 0",
                    )
                )
        if bs is not None and ds is not None and (ni is None or ni > 0) and ds < bs:
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.{period_attr}.weighted_avg_shares_diluted",
                    message=f"Diluted shares ({ds}) cannot be less than basic shares ({bs}) when Net Income > 0.",
                    actual_value=f"diluted={ds} < basic={bs}",
                    expected_value=f"diluted >= {bs}",
                )
            )

    # Gross CapEx magnitude non-negativity (FCF formula subtracts Net CapEx)
    for cap_attr in (
        "q_gross_capex_ppe_purchases",
        "q_prior_gross_capex_ppe_purchases",
        "cum_gross_capex_ppe_purchases",
        "cum_prior_gross_capex_ppe_purchases",
    ):
        cap_val = getattr(b.cash_flow, cap_attr).value
        if cap_val is not None and cap_val < 0:
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.cash_flow.{cap_attr}",
                    message=f"Gross CapEx ({cap_val}) stored as negative; magnitude convention (>= 0) required so FCF = OCF - Net CapEx does not double-invert.",
                    actual_value=str(cap_val),
                    expected_value=str(abs(cap_val)),
                )
            )

    # EPS dilution, disclosed 100x percentage-point bounds, and implied statement ratio bounds
    for period_attr, period_obj in (
        ("current_quarter", b.financials.current_quarter),
        ("prior_year_quarter", b.financials.prior_year_quarter),
        ("cumulative_period", b.financials.cumulative_period),
        ("prior_year_cumulative", b.financials.prior_year_cumulative),
    ):
        if period_obj is None:
            continue
        ni = period_obj.net_income.value
        beps = period_obj.eps_basic.value
        deps = period_obj.eps_diluted.value
        if beps is not None and deps is not None and (ni is None or ni > 0) and deps > beps + Decimal("0.01"):
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.{period_attr}.eps_diluted",
                    message=f"Diluted EPS ({deps}) exceeds Basic EPS ({beps}) while Net Income > 0.",
                    actual_value=f"eps_diluted={deps} > eps_basic={beps}",
                    expected_value=f"eps_diluted <= {beps}",
                )
            )

        for pct_field, lo_pct, hi_pct in (
            ("disclosed_gross_margin_pct", Decimal("-100"), Decimal("100")),
            ("mda_products_gross_margin_pct", Decimal("-100"), Decimal("100")),
            ("mda_services_gross_margin_pct", Decimal("-100"), Decimal("100")),
            ("disclosed_operating_margin_pct", Decimal("-200"), Decimal("100")),
            ("disclosed_effective_tax_rate_pct", Decimal("-100"), Decimal("100")),
        ):
            pv = getattr(period_obj, pct_field).value
            if pv is not None and not (lo_pct <= pv <= hi_pct):
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.financials.{period_attr}.{pct_field}",
                        message=f"Disclosed percentage '{pct_field}' ({pv}%) violates domain bound [{lo_pct}%, {hi_pct}%].",
                        actual_value=str(pv),
                        expected_value=f"[{lo_pct}, {hi_pct}]",
                    )
                )

        rev = period_obj.total_net_sales.value
        if rev is not None and rev > 0:
            gm = period_obj.gross_margin_dollars.value
            if gm is None and period_obj.cost_of_sales_total.value is not None:
                gm = rev - period_obj.cost_of_sales_total.value
            opinc = period_obj.operating_income.value
            sbc = period_obj.stock_based_compensation_expense.value
            for r_name, num_val, lo_r, hi_r in (
                ("implied_gross_margin_ratio", gm, Decimal("-1"), Decimal("1")),
                ("implied_operating_margin_ratio", opinc, Decimal("-2"), Decimal("1")),
                ("implied_sbc_to_sales_ratio", sbc, Decimal("0"), Decimal("0.5")),
            ):
                if num_val is not None:
                    ratio = num_val / rev
                    if not (lo_r <= ratio <= hi_r):
                        issues.append(
                            AuditIssue(
                                rule_id="R1_BOUNDS_VIOLATION",
                                brief_rule=1,
                                severity="ERROR",
                                target="bundle",
                                location=f"{tkr}.financials.{period_attr}.{r_name}",
                                message=f"Implied {r_name} ({float(ratio):.1%}) violates domain bound [{float(lo_r):.0%}, {float(hi_r):.0%}].",
                                actual_value=f"{float(ratio):.4f}",
                                expected_value=f"[{lo_r}, {hi_r}]",
                            )
                        )

    # Segment operating margin & sales mix sum (= 100% +/- 0.5%) bounds
    seg_q_sales: list[Decimal] = []
    for idx, seg in enumerate(b.segments.reportable_segments):
        if seg.q_net_sales.value is not None:
            if seg.q_net_sales.value < 0:
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.segments.reportable_segments[{idx}].q_net_sales",
                        message=f"Segment '{seg.segment_name}' net sales ({seg.q_net_sales.value}) cannot be negative.",
                        actual_value=str(seg.q_net_sales.value),
                        expected_value=">= 0",
                    )
                )
            seg_q_sales.append(seg.q_net_sales.value)
        for m_attr in ("q_disclosed_operating_margin_pct", "cum_disclosed_operating_margin_pct"):
            mv = getattr(seg, m_attr).value
            if mv is not None and not (Decimal("-200") <= mv <= Decimal("100")):
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="bundle",
                        location=f"{tkr}.segments.reportable_segments[{idx}].{m_attr}",
                        message=f"Segment '{seg.segment_name}' operating margin ({mv}%) outside [-200%, +100%].",
                        actual_value=str(mv),
                        expected_value="[-200, 100]",
                    )
                )

    cons_q_rev = b.segments.consolidated_net_sales_q.value or b.financials.current_quarter.total_net_sales.value
    if seg_q_sales and cons_q_rev is not None and cons_q_rev > 0:
        mix_sum = sum(seg_q_sales) / cons_q_rev
        if not (Decimal("0.995") <= mix_sum <= Decimal("1.005")):
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.segments.reportable_segments[q_net_sales_mix_sum]",
                    message=f"Reportable segment sales mix sums to {float(mix_sum):.2%}, violating 100.0% +/- 0.5%.",
                    actual_value=f"{float(mix_sum):.4f}",
                    expected_value="[0.995, 1.005]",
                )
            )

    # Operational KPI count positivity & mix bounds
    for idx, kpi in enumerate(b.financials.operational_kpis):
        kv = kpi.value.value
        if kv is None:
            continue
        if kpi.unit == "count" and kv <= 0:
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.operational_kpis[{idx}]({kpi.metric_name})",
                    message=f"Count KPI '{kpi.metric_name}' ({kv}) must be > 0.",
                    actual_value=str(kv),
                    expected_value="> 0",
                )
            )
        elif kpi.unit == "percent" and "mix" in kpi.metric_name.lower() and not (Decimal("0") <= kv <= Decimal("100")):
            issues.append(
                AuditIssue(
                    rule_id="R1_BOUNDS_VIOLATION",
                    brief_rule=1,
                    severity="ERROR",
                    target="bundle",
                    location=f"{tkr}.financials.operational_kpis[{idx}]({kpi.metric_name})",
                    message=f"Mix KPI '{kpi.metric_name}' ({kv}%) must be within [0%, 100%].",
                    actual_value=str(kv),
                    expected_value="[0, 100]",
                )
            )


def _audit_bundle_against_source_pdf(
    b: DocumentExtractionBundle,
    src: SourceDocument,
    tkr: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    """Gate 1 PDF audit: verify per-field citation pages (auto-healing unambiguous page+bbox mismatches)
    and scan the source PDF for YoY-only, Ex-FX, or capital-policy disclosures omitted from the bundle.
    """

    def _walk_citations(node: Any, path: str, *, is_pct_ctx: bool = False) -> None:
        if isinstance(node, CitedNumber):
            if (
                node.value is not None
                and node.page is not None
                and not is_pct_ctx
                and "pct" not in path.lower()
                and abs(float(node.value)) >= 100
            ):
                val_f = float(node.value)
                if not src.page_has_value(node.page, val_f):
                    cand_pages = src.pages_with_value(val_f)
                    if cand_pages:
                        old_page = node.page
                        can_fix = bool(fix and len(cand_pages) == 1)
                        fix_msg: str | None = None
                        if can_fix:
                            true_page = cand_pages[0]
                            recovered_bbox = src.find_normalized_bbox(true_page, val_f)
                            node.page = true_page
                            node.bbox = recovered_bbox
                            fix_msg = (
                                f"Re-anchored citation from p. {old_page} to p. {true_page}"
                                + (" with recovered PyMuPDF bbox." if recovered_bbox else " (cleared stale bbox).")
                            )
                        issues.append(
                            AuditIssue(
                                rule_id="R1_CITATION_PAGE_MISMATCH",
                                brief_rule=1,
                                severity="WARNING",
                                target="bundle",
                                location=path,
                                message=(
                                    f"Field cites p. {old_page} for value {val_f:,.0f}, which only appears on "
                                    f"p. {', '.join(map(str, cand_pages[:3]))}."
                                ),
                                actual_value=f"p. {old_page}",
                                expected_value=f"p. {', '.join(map(str, cand_pages[:3]))}",
                                auto_fixed=can_fix,
                                fix_action=fix_msg,
                            )
                        )
            return

        if isinstance(node, BaseModel):
            sub_pct = is_pct_ctx or (getattr(node, "unit", None) == "percent")
            for field_name in type(node).model_fields:
                _walk_citations(getattr(node, field_name), f"{path}.{field_name}", is_pct_ctx=sub_pct)
        elif isinstance(node, list):
            for idx, item in enumerate(node):
                _walk_citations(item, f"{path}[{idx}]", is_pct_ctx=is_pct_ctx)

    _walk_citations(b, tkr)

    # Build a normalized text + percentage corpus from the bundle for pre-render disclosure coverage checks
    texts: list[str] = []

    def _collect_bundle_corpus(node: Any) -> None:
        if isinstance(node, CitedText):
            if node.value:
                texts.append(node.value)
            return
        if isinstance(node, CitedNumber):
            if node.value is not None:
                v = node.value
                texts.append(f"{v}%")
                if v == v.to_integral_value():
                    texts.append(f"{int(v)}%")
            return
        if isinstance(node, BaseModel):
            for fname in type(node).model_fields:
                val = getattr(node, fname)
                if isinstance(val, str):
                    texts.append(val)
                else:
                    _collect_bundle_corpus(val)
        elif isinstance(node, list):
            for item in node:
                if isinstance(item, str):
                    texts.append(item)
                else:
                    _collect_bundle_corpus(item)

    _collect_bundle_corpus(b)
    corpus = re.sub(r"\s+", " ", " ".join(texts)).lower()
    seg_exfx_by_name: dict[str, set[float]] = {}
    for s in b.segments.reportable_segments:
        vals: set[float] = set()
        for ex_attr in ("q_disclosed_ex_fx_yoy_pct", "q_disclosed_operating_income_ex_fx_yoy_pct"):
            ev_cn = getattr(s, ex_attr, None)
            if ev_cn is not None and ev_cn.value is not None:
                vals.add(round(float(ev_cn.value), 4))
        seg_exfx_by_name[s.segment_name] = vals

    cons_exfx: set[float] = set()
    for c_cn in (
        b.financials.disclosed_q_net_sales_ex_fx_yoy_pct,
        b.financials.disclosed_cum_net_sales_ex_fx_yoy_pct,
        b.financials.current_quarter.disclosed_operating_income_ex_fx_yoy_pct,
        b.financials.cumulative_period.disclosed_operating_income_ex_fx_yoy_pct
        if b.financials.cumulative_period
        else None,
    ):
        if c_cn is not None and c_cn.value is not None:
            cons_exfx.add(round(float(c_cn.value), 4))

    seen: set[tuple[str, str]] = set()
    seg_names = list(seg_exfx_by_name.keys())
    for page_no, flat in enumerate(src.page_flat, start=1):
        for bullet in re.split(r"•", flat):
            bullet = bullet.strip()
            if not bullet:
                continue
            snippet = bullet[:180]
            if not DOLLAR_AMOUNT_RE.search(bullet):
                for m in YOY_ONLY_RE.finditer(bullet):
                    pct = m.group(1)
                    key = ("yoy", f"{pct}|{snippet[:60]}")
                    if key in seen or f"{pct}%" in corpus:
                        continue
                    seen.add(key)
                    issues.append(
                        AuditIssue(
                            rule_id="R2_YOY_ONLY_DROPPED",
                            brief_rule=2,
                            severity="WARNING",
                            target="bundle",
                            location=f"{tkr} source p. {page_no}",
                            message=f"Source discloses YoY-only change ({pct}%) absent from extraction bundle.",
                            actual_value="absent",
                            expected_value=f"Extract {pct}% (\"{snippet}\")",
                        )
                    )
            for rx in EX_FX_RES:
                for m in rx.finditer(bullet):
                    pct_num = round(float(m.group(1)), 4)
                    target_seg = next(
                        (
                            n
                            for n in sorted(seg_names, key=len, reverse=True)
                            if re.search(rf"\b{re.escape(n)}\b", bullet[: m.start()])
                        ),
                        None,
                    )
                    present = (
                        pct_num in seg_exfx_by_name.get(target_seg, set())
                        if target_seg
                        else pct_num in cons_exfx
                    )
                    key = ("exfx", f"{target_seg}|{m.group(1)}")
                    if present or key in seen:
                        continue
                    seen.add(key)
                    issues.append(
                        AuditIssue(
                            rule_id="R2_EX_FX_DISCLOSED_MISSING",
                            brief_rule=2,
                            severity="WARNING",
                            target="bundle",
                            location=f"{tkr} source p. {page_no}",
                            message=(
                                f"Source discloses {m.group(1)}% Ex-FX growth for "
                                f"{target_seg or 'consolidated net sales'}, but bundle has no matching Ex-FX field."
                            ),
                            actual_value="absent",
                            expected_value=f"{m.group(1)}% (\"{snippet}\")",
                        )
                    )
        for m in CAPITAL_POLICY_RE.finditer(flat):
            sentence = m.group(0).strip()
            probe = re.search(r"intends to\s+(\w+\s+\w+\s+\w+)", sentence, re.IGNORECASE)
            probe_txt = f"intends to {probe.group(1)}".lower() if probe else sentence.lower()[:40]
            key = ("policy", probe_txt)
            if probe_txt in corpus or key in seen:
                continue
            seen.add(key)
            issues.append(
                AuditIssue(
                    rule_id="R4_DISCLOSED_DATA_OMITTED",
                    brief_rule=4,
                    severity="WARNING",
                    target="bundle",
                    location=f"{tkr} source p. {page_no}",
                    message="Source states a forward capital-return policy absent from extraction bundle.",
                    actual_value="absent",
                    expected_value=sentence[:180],
                )
            )


def enforce_bundle_gate(
    bundle: DocumentExtractionBundle,
    bundle_issues: list[AuditIssue],
    validation_report: Any,
    *,
    out_dir: Path,
    strict: bool = False,
) -> None:
    """Gate 1 pre-render enforcement: block PDF/Excel generation and quarantine bundle on FAIL or open ERROR."""
    tkr = bundle.classification.ticker.upper()
    open_errors = [i for i in bundle_issues if i.severity == "ERROR" and not i.auto_fixed]
    open_warnings = [i for i in bundle_issues if i.severity == "WARNING" and not i.auto_fixed]
    fail_count = int(getattr(validation_report, "fail_count", 0))

    if fail_count > 0 or open_errors or (strict and open_warnings):
        q_dir = out_dir / "quarantine"
        q_dir.mkdir(parents=True, exist_ok=True)
        q_path = q_dir / f"{tkr}_failed_bundle.json"
        payload = {
            "ticker": tkr,
            "accounting_fail_count": fail_count,
            "open_bundle_error_count": len(open_errors),
            "open_bundle_warning_count": len(open_warnings),
            "validation_report": (
                validation_report.model_dump(mode="json")
                if hasattr(validation_report, "model_dump")
                else str(validation_report)
            ),
            "bundle_issues": [i.model_dump(mode="json") for i in bundle_issues],
            "bundle": bundle.model_dump(mode="json"),
        }
        q_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
        raise BundleGateError(
            f"Pre-render Gate 1 blocked {tkr}: accounting_fails={fail_count}, "
            f"open_bundle_errors={len(open_errors)}, open_bundle_warnings={len(open_warnings)}. "
            f"Quarantined bundle diagnostic to {q_path}.",
            ticker=tkr,
            bundle_issues=bundle_issues,
            fail_count=fail_count,
            quarantined_path=q_path,
        )


# ---------------------------------------------------------------------------
# Layer 2: Post-Render `.xlsx` Workbook Formula & Compliance Auditor + Auto-Fixer
# ---------------------------------------------------------------------------


def _is_negative_expense_row(label: str, sheet_name: str) -> bool:
    low = label.lower()
    if "non-operating" in low or "other income" in low or "equity-method" in low:
        return False
    if "provision for income taxes" in low or "income tax expense" in low:
        return True
    if sheet_name == "Segments" and "reconciling item:" in low and "expense" in low:
        return True
    if low.startswith("opex:") or "cost of sales" in low:
        return True
    return False


def _expense_mag_yoy_formula(cur_cell: str, prior_cell: str) -> str:
    return (
        f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell}),{prior_cell}=0),"",'
        f"(ABS({cur_cell})-ABS({prior_cell}))/ABS({prior_cell}))"
    )


def _sign_safe_yoy_formula(cur_cell: str, prior_cell: str) -> str:
    return (
        f'=IF(OR(ISBLANK({cur_cell}),ISBLANK({prior_cell}),{prior_cell}=0),"",'
        f'IF(AND({prior_cell}<0,{cur_cell}>0),"Loss-to-Profit",'
        f'IF(AND({prior_cell}>0,{cur_cell}<0),"Profit-to-Loss",'
        f"({cur_cell}-{prior_cell})/ABS({prior_cell}))))"
    )


BARE_SUM_RANGE_RE = re.compile(r"^=\s*SUM\(\s*(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)\s*\)\s*$", re.IGNORECASE)


def _check_empty_sum_zero_trap(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    sheet_name: str,
    coord: str,
    raw_formula: str,
    eval_res: Any,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    """Flag bare `=SUM(A5:A9)` formulas that fabricate `0` when every cell in the summed range is blank."""
    m = BARE_SUM_RANGE_RE.match(raw_formula)
    if not m or eval_res not in (0, 0.0):
        return
    rng = m.group(1)
    start_ref, end_ref = rng.split(":")
    sm, em = CELL_REF_RE.match(start_ref), CELL_REF_RE.match(end_ref)
    if not sm or not em:
        return
    c1, r1 = column_index_from_string(sm.group(1)), int(sm.group(2))
    c2, r2 = column_index_from_string(em.group(1)), int(em.group(2))
    has_numeric = False
    for rr in range(min(r1, r2), max(r1, r2) + 1):
        for cc in range(min(c1, c2), max(c1, c2) + 1):
            v = ev.eval_cell(f"{get_column_letter(cc)}{rr}")
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                has_numeric = True
                break
        if has_numeric:
            break
    if not has_numeric:
        guarded = f'=IF(COUNT({rng})=0,"",SUM({rng}))'
        issues.append(
            AuditIssue(
                rule_id="R1_EMPTY_SUM_ZERO_TRAP",
                brief_rule=1,
                severity="ERROR",
                target="workbook",
                workbook_name=wb_name,
                location=f"{sheet_name}!{coord}",
                message=f"Bare {raw_formula} evaluates to 0 across an all-blank range ({rng}), fabricating a $0 total for an omitted period.",
                actual_value=f"{raw_formula} -> 0",
                expected_value=guarded,
                auto_fixed=fix,
                fix_action=f"Wrapped {coord} in COUNT({rng})=0 blank guard." if fix else None,
            )
        )
        if fix:
            ws[coord].value = guarded


def audit_openpyxl_workbook(
    wb: Workbook,
    *,
    workbook_name: str,
    fix: bool = False,
    source_dir: Path | None = None,
    workbook_dir: Path | None = None,
    check_source: bool = True,
) -> list[AuditIssue]:
    """Audit (and optionally repair) an in-memory `openpyxl.Workbook` object before or after disk write."""
    wb_name = workbook_name
    issues: list[AuditIssue] = []
    evaluators: dict[str, ExcelSheetEvaluator] = {}
    shared_visiting: set[tuple[str, str]] = set()
    for name in wb.sheetnames:
        evaluators[name] = ExcelSheetEvaluator(
            wb[name], peer_evaluators=evaluators, shared_visiting=shared_visiting
        )

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        ev = evaluators[sheet_name]
        is_bi_feed = sheet_name == "BI_Fact_Feed"

        # --- Check A: Row 2 Subtitle & Sheet Text Editorial / Narrative Hygiene (Rule 3) ---
        if not is_bi_feed:
            sub_val = ws.cell(row=2, column=1).value
            if isinstance(sub_val, str):
                sub_hits = _scan_text_violations(sub_val)
                if sub_hits:
                    issues.append(
                        AuditIssue(
                            rule_id="R3_EDITORIAL_TELEMETRY",
                            brief_rule=3,
                            severity="WARNING",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"{sheet_name}!A2",
                            message=f"Worksheet subtitle contains editorial/pipeline commentary ({sub_hits[0][2]}).",
                            actual_value=sub_val,
                            expected_value=FACTUAL_SUBTITLE,
                            auto_fixed=fix,
                            fix_action="Replaced Row 2 subtitle with neutral factual unit/color legend." if fix else None,
                        )
                    )
                    if fix:
                        ws.cell(row=2, column=1, value=FACTUAL_SUBTITLE)

        # Scan all cells on sheet for formula evaluation errors, font color discipline, and prohibited prose
        min_scan_row = 2 if is_bi_feed else 4
        min_data_row = 2 if is_bi_feed else 5
        for r in range(min_scan_row, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(row=r, column=c)
                val = cell.value
                coord = f"{get_column_letter(c)}{r}"

                # Formula error check & Wall Street black/blue color discipline (Rule 1)
                if r >= min_data_row and isinstance(val, str) and val.startswith("="):
                    eval_res = ev.eval_cell(coord)
                    if isinstance(eval_res, str) and eval_res.startswith("#"):
                        issues.append(
                            AuditIssue(
                                rule_id="R1_FORMULA_ERROR",
                                brief_rule=1,
                                severity="ERROR",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"{sheet_name}!{coord}",
                                message=f"Formula evaluates to Excel error {eval_res}.",
                                actual_value=f"{val} -> {eval_res}",
                                expected_value="Valid numeric or string formula result",
                            )
                        )
                    else:
                        _check_empty_sum_zero_trap(
                            ws, ev, wb_name, sheet_name, coord, val, eval_res, issues, fix=fix
                        )
                    color = (cell.font.color.rgb if cell.font and cell.font.color else "") or ""
                    if not color.endswith("000000"):
                        issues.append(
                            AuditIssue(
                                rule_id="R1_COLOR_DISCIPLINE",
                                brief_rule=1,
                                severity="WARNING",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"{sheet_name}!{coord}",
                                message="Derived Excel formula cell must use black font (#000000).",
                                actual_value=color or "unset",
                                expected_value="00000000",
                                auto_fixed=fix,
                                fix_action="Set formula cell font color to black (#000000)." if fix else None,
                            )
                        )
                        if fix:
                            bold = bool(cell.font.bold) if cell.font else False
                            cell.font = Font(name="Calibri", size=10, bold=bold, color="000000")
                elif (
                    r >= min_data_row
                    and isinstance(val, (int, float))
                    and not isinstance(val, bool)
                    and sheet_name not in ("Notes", "BI_Fact_Feed")
                ):
                    color = (cell.font.color.rgb if cell.font and cell.font.color else "") or ""
                    if not color.endswith("0000FF"):
                        issues.append(
                            AuditIssue(
                                rule_id="R1_COLOR_DISCIPLINE",
                                brief_rule=1,
                                severity="WARNING",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"{sheet_name}!{coord}",
                                message="Extracted numeric literal cell must use blue font (#0000FF).",
                                actual_value=color or "unset",
                                expected_value="000000FF",
                                auto_fixed=fix,
                                fix_action="Set numeric literal font color to blue (#0000FF)." if fix else None,
                            )
                        )
                        if fix:
                            bold = bool(cell.font.bold) if cell.font else False
                            cell.font = Font(name="Calibri", size=10, bold=bold, color="0000FF")

                # Check comment author for vendor branding leakage (Rule 3)
                if cell.comment is not None and "reducto" in (cell.comment.author or "").lower():
                    issues.append(
                        AuditIssue(
                            rule_id="R3_EDITORIAL_TELEMETRY",
                            brief_rule=3,
                            severity="WARNING",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"{sheet_name}!{coord}.comment",
                            message=f"Cell comment author exposes vendor branding ('{cell.comment.author}').",
                            actual_value=cell.comment.author,
                            expected_value="Filing Provenance",
                            auto_fixed=fix,
                            fix_action="Updated comment author to 'Filing Provenance'." if fix else None,
                        )
                    )
                    if fix:
                        cell.comment.author = "Filing Provenance"

                if not isinstance(val, str) or val.startswith("="):
                    continue
                hits = _scan_text_violations(val, include_advisory=True)
                for r_id, cat, phrase in hits:
                    can_clean_row = fix and r_id in (
                        "R3_SAFE_HARBOR_BOILERPLATE",
                        "R3_EDITORIAL_TELEMETRY",
                        "R3_PROMOTIONAL_SUPERLATIVE",
                    )
                    fix_desc: str | None = None
                    if can_clean_row:
                        sanitized = _sanitize_highlight_text(val) if r_id != "R3_EDITORIAL_TELEMETRY" else None
                        if sanitized and r_id == "R3_PROMOTIONAL_SUPERLATIVE":
                            ws.cell(row=r, column=c, value=sanitized)
                            fix_desc = f"Rewrote cell text to neutral fact: '{sanitized}'"
                        elif sheet_name in ("Financials", "Guidance") and r_id in (
                            "R3_SAFE_HARBOR_BOILERPLATE",
                            "R3_PROMOTIONAL_SUPERLATIVE",
                        ):
                            for clear_c in range(1, ws.max_column + 1):
                                ws.cell(row=r, column=clear_c).value = None
                            fix_desc = "Cleared non-factual boilerplate/promotional row."
                        elif sheet_name == "Notes" and r_id == "R3_EDITORIAL_TELEMETRY":
                            cleaned_note = re.sub(
                                r",?\s*confirming zero column drift across statement columns",
                                "",
                                val,
                                flags=re.IGNORECASE,
                            )
                            cleaned_note = re.sub(
                                r"3-way revenue tie-out confirmed:\s*", "", cleaned_note, flags=re.IGNORECASE
                            )
                            cleaned_note = re.sub(
                                r"\s*\(Zero-Hallucination Policy\)", "", cleaned_note, flags=re.IGNORECASE
                            )
                            if cleaned_note != val and not _scan_text_violations(cleaned_note):
                                ws.cell(row=r, column=c, value=cleaned_note)
                                fix_desc = "Stripped editorial commentary clause from Notes cell."
                            else:
                                for clear_c in range(1, ws.max_column + 1):
                                    ws.cell(row=r, column=clear_c).value = None
                                fix_desc = "Cleared internal Reducto telemetry row from LP-facing Notes sheet."
                        else:
                            can_clean_row = False
                    issues.append(
                        AuditIssue(
                            rule_id=r_id,
                            brief_rule=3,
                            severity="WARNING" if r_id in ADVISORY_TEXT_RULE_IDS else "ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"{sheet_name}!{coord}",
                            message=f"{cat} ('{phrase}') found in cell text.",
                            actual_value=val[:140],
                            expected_value="Factual disclosure only",
                            auto_fixed=can_clean_row,
                            fix_action=fix_desc,
                        )
                    )

        # --- Check B: Sheet-Specific Financial, Formula, Period & Omission Rules ---
        if sheet_name == "Financials":
            _audit_financials_sheet(ws, ev, wb_name, issues, fix=fix)
        elif sheet_name == "Segments":
            _audit_segments_sheet(ws, ev, wb_name, issues, fix=fix)
        elif sheet_name == "Cash Flow":
            _audit_cash_flow_sheet(ws, ev, wb_name, issues, fix=fix)
        elif sheet_name == "Guidance":
            _audit_guidance_sheet(ws, ev, wb_name, issues, fix=fix)
        elif sheet_name == "BI_Fact_Feed":
            _audit_bi_fact_feed_sheet(ws, ev, wb_name, issues)

    # --- Check C: Cross-Sheet Reconciliation (`Financials` vs. `Segments`) ---
    if "Financials" in wb.sheetnames and "Segments" in wb.sheetnames:
        _audit_cross_sheet_reconciliation(
            wb["Financials"],
            evaluators["Financials"],
            wb["Segments"],
            evaluators["Segments"],
            wb_name,
            issues,
        )

    # --- Check D: Completeness & consistency checks that need no source document ---
    if "Cash Flow" in wb.sheetnames:
        _audit_cash_flow_prior_period_gaps(wb["Cash Flow"], wb_name, issues)
    _audit_cross_tab_metric_consistency(wb, evaluators, wb_name, issues)

    # --- Check E: Source-document checks (citation pages, disclosed-but-omitted data) ---
    if check_source:
        sources = _discover_source_documents(wb, workbook_dir, source_dir)
        if sources:
            _audit_citation_pages(wb, sources, wb_name, issues)
            _audit_kpi_prior_period_source_gaps(wb, sources, wb_name, issues)
            _audit_source_disclosure_coverage(wb, sources, wb_name, issues)

    return issues


def audit_workbook(
    xlsx_path: Path,
    *,
    fix: bool = False,
    output_path: Path | None = None,
    source_dir: Path | None = None,
    check_source: bool = True,
) -> WorkbookAuditReport:
    """Audit a rendered `.xlsx` workbook on disk against Rules 1–4 and optionally repair defects in-place."""
    wb = load_workbook(xlsx_path, data_only=False)
    issues = audit_openpyxl_workbook(
        wb,
        workbook_name=xlsx_path.name,
        fix=fix,
        source_dir=source_dir,
        workbook_dir=xlsx_path.parent,
        check_source=check_source,
    )
    if fix:
        target_out = output_path or xlsx_path
        wb.save(target_out)

    return WorkbookAuditReport(workbook_path=str(output_path or xlsx_path), issues=issues)


def publish_validated_workbook(
    wb: Workbook,
    output_path: Path,
    *,
    fix: bool = True,
    strict: bool = False,
    source_dir: Path | None = None,
    check_source: bool = True,
    quarantine_dir: Path | None = None,
) -> WorkbookAuditReport:
    """Gate 2 pre-publish enforcement: validate & heal `wb` in memory, atomically publish to `output_path`
    when clean, or divert to `quarantine/` and raise `WorkbookValidationError` without polluting `out/`.
    """
    issues = audit_openpyxl_workbook(
        wb,
        workbook_name=output_path.name,
        fix=fix,
        source_dir=source_dir,
        workbook_dir=output_path.parent,
        check_source=check_source,
    )
    report = WorkbookAuditReport(workbook_path=str(output_path), issues=issues)

    if report.error_count > 0 or (strict and report.warning_count > 0):
        q_dir = quarantine_dir or (output_path.parent / "quarantine")
        q_dir.mkdir(parents=True, exist_ok=True)
        q_path = q_dir / output_path.name
        wb.save(q_path)
        report.published = False
        report.quarantined_path = str(q_path)
        raise WorkbookValidationError(
            f"Pre-publish Gate 2 blocked {output_path.name}: open_errors={report.error_count}, "
            f"open_warnings={report.warning_count}. Quarantined draft workbook to {q_path}.",
            report=report,
            quarantined_path=q_path,
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    staging_path = output_path.parent / f".staging_{os.getpid()}_{output_path.name}"
    try:
        wb.save(staging_path)
        staging_path.replace(output_path)
    except Exception:
        if staging_path.exists():
            staging_path.unlink()
        raise

    return report


def _check_negative_expense_yoy_cell(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    sheet_name: str,
    row: int,
    cur_col: str,
    prior_col: str,
    yoy_col: str,
    label: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    if not _is_negative_expense_row(label, sheet_name):
        return
    cur_v = ev.eval_cell(f"{cur_col}{row}")
    prior_v = ev.eval_cell(f"{prior_col}{row}")
    yoy_raw = ws[f"{yoy_col}{row}"].value
    yoy_v = ev.eval_cell(f"{yoy_col}{row}")
    if (
        isinstance(cur_v, (int, float))
        and isinstance(prior_v, (int, float))
        and cur_v < 0
        and prior_v < 0
        and isinstance(yoy_raw, str)
        and "ABS(" in yoy_raw
        and f"ABS({cur_col}{row})" not in yoy_raw
    ):
        true_mag_pct = (abs(cur_v) - abs(prior_v)) / abs(prior_v)
        if isinstance(yoy_v, (int, float)) and (yoy_v * true_mag_pct < 0 or abs(yoy_v - true_mag_pct) > 1e-6):
            new_f = _expense_mag_yoy_formula(f"{cur_col}{row}", f"{prior_col}{row}")
            issues.append(
                AuditIssue(
                    rule_id="R1_EXPENSE_SIGN_INVERSION",
                    brief_rule=1,
                    severity="ERROR",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"{sheet_name}!{yoy_col}{row}",
                    message=f"Negative-signed expense row '{label}' inverts YoY % direction ({yoy_v:+.1%} instead of {true_mag_pct:+.1%}).",
                    actual_value=f"{yoy_v:+.1%} ({yoy_raw})",
                    expected_value=f"{true_mag_pct:+.1%} ({new_f})",
                    auto_fixed=fix,
                    fix_action=f"Rewrote {yoy_col}{row} to magnitude-aware YoY formula." if fix else None,
                )
            )
            if fix:
                ws[f"{yoy_col}{row}"].value = new_f


def _check_sign_flip_yoy_cell(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    sheet_name: str,
    row: int,
    cur_col: str,
    prior_col: str,
    yoy_col: str,
    label: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    """Ensure YoY % cells guard zero-crossing periods (`Loss-to-Profit` / `Profit-to-Loss`)."""
    if _is_negative_expense_row(label, sheet_name):
        return
    yoy_cell = ws[f"{yoy_col}{row}"]
    num_fmt = str(yoy_cell.number_format or "")
    if "%" not in num_fmt:
        return
    cur_v = ev.eval_cell(f"{cur_col}{row}")
    prior_v = ev.eval_cell(f"{prior_col}{row}")
    yoy_v = ev.eval_cell(f"{yoy_col}{row}")
    if (
        isinstance(cur_v, (int, float))
        and isinstance(prior_v, (int, float))
        and not isinstance(cur_v, bool)
        and not isinstance(prior_v, bool)
        and cur_v * prior_v < 0
        and isinstance(yoy_v, (int, float))
        and not isinstance(yoy_v, bool)
    ):
        expected_tag = "Loss-to-Profit" if prior_v < 0 < cur_v else "Profit-to-Loss"
        new_f = _sign_safe_yoy_formula(f"{cur_col}{row}", f"{prior_col}{row}")
        issues.append(
            AuditIssue(
                rule_id="R1_SIGN_FLIP_LOGIC",
                brief_rule=1,
                severity="ERROR",
                target="workbook",
                workbook_name=wb_name,
                location=f"{sheet_name}!{yoy_col}{row}",
                message=(
                    f"Sign-flip period on '{label}' ({prior_col}{row}={prior_v:,.0f} -> {cur_col}{row}={cur_v:,.0f}) "
                    f"outputs numeric YoY % ({yoy_v:+.1%}) instead of '{expected_tag}'."
                ),
                actual_value=f"{yoy_v:+.1%} ({yoy_cell.value})",
                expected_value=f"{expected_tag} ({new_f})",
                auto_fixed=fix,
                fix_action=f"Added sign-flip guard ({expected_tag}) to {yoy_col}{row}." if fix else None,
            )
        )
        if fix:
            yoy_cell.value = new_f


def _check_numeric_bound(
    ev: ExcelSheetEvaluator,
    wb_name: str,
    sheet_name: str,
    coord: str,
    label: str,
    issues: list[AuditIssue],
    *,
    low_bound: float | None = None,
    high_bound: float | None = None,
    strict_positive: bool = False,
    bound_desc: str,
) -> None:
    val = ev.eval_cell(coord)
    if not isinstance(val, (int, float)) or isinstance(val, bool):
        return
    fval = float(val)
    violated = False
    if strict_positive and fval <= 0.0:
        violated = True
    if low_bound is not None and fval < low_bound - 1e-9:
        violated = True
    if high_bound is not None and fval > high_bound + 1e-9:
        violated = True
    if violated:
        issues.append(
            AuditIssue(
                rule_id="R1_BOUNDS_VIOLATION",
                brief_rule=1,
                severity="ERROR",
                target="workbook",
                workbook_name=wb_name,
                location=f"{sheet_name}!{coord}",
                message=f"'{label}' value ({fval:g}) violates domain bound ({bound_desc}).",
                actual_value=f"{fval:g}",
                expected_value=bound_desc,
            )
        )


def _audit_financials_sheet(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    seen_lines_by_ticker: dict[str, dict[tuple[str, Any], int]] = {}
    pnl_by_ticker: dict[str, dict[str, int]] = {}
    share_units_seen: dict[str, set[str]] = {}
    share_rows_by_ticker: dict[str, dict[tuple[str, str], int]] = {}
    eps_rows_by_ticker: dict[str, dict[str, int]] = {}
    tax_signs_seen: dict[str, float] = {}

    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "").strip()
        label = str(ws.cell(row=r, column=3).value or "").strip()
        unit = str(ws.cell(row=r, column=4).value or "").strip()
        scope = str(ws.cell(row=r, column=12).value or "").strip()
        if not tkr or not label:
            continue

        low = label.lower()
        norm_label = re.sub(r"^opex:\s*", "", low).strip()
        e_val = ev.eval_cell(f"E{r}")
        f_val = ev.eval_cell(f"F{r}")

        # 1. Duplicate statement line items (e.g., Cost of Sales + OpEx: Cost of sales)
        t_seen = seen_lines_by_ticker.setdefault(tkr, {})
        sig = (norm_label, e_val)
        if isinstance(e_val, (int, float)) and sig in t_seen:
            first_r = t_seen[sig]
            issues.append(
                AuditIssue(
                    rule_id="R1_DUPLICATE_LINE_ITEM",
                    brief_rule=1,
                    severity="WARNING",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"Financials!C{r}",
                    message=f"Duplicate line item '{label}' ({e_val:,.0f}) repeats row {first_r}.",
                    actual_value=f"Row {r}: {label} = {e_val}",
                    expected_value=f"Single row (already on Row {first_r})",
                )
            )
        elif isinstance(e_val, (int, float)):
            t_seen[sig] = r

        # Track P&L waterfall anchors per ticker
        t_pnl = pnl_by_ticker.setdefault(tkr, {})
        if low == "income before income taxes":
            t_pnl["pretax"] = r
        elif low == "provision for income taxes":
            t_pnl["tax"] = r
            if isinstance(e_val, (int, float)) and e_val != 0:
                tax_signs_seen[tkr] = float(e_val)
        elif "equity-method investment" in low:
            t_pnl["equity_method"] = r
        elif low == "net income":
            t_pnl["net_income"] = r

        # Track every share-count unit used on the sheet (per ticker, all rows — not just the last one)
        if "weighted-average" in low and "shares" in low and unit in ("millions", "thousands"):
            share_units_seen.setdefault(tkr, set()).add(unit)
            t_sh = share_rows_by_ticker.setdefault(tkr, {})
            if "basic" in low:
                t_sh[("basic", unit)] = r
            elif "diluted" in low:
                t_sh[("diluted", unit)] = r
            for sc in ("E", "F", "I", "J"):
                _check_numeric_bound(
                    ev, wb_name, "Financials", f"{sc}{r}", label, issues, strict_positive=True, bound_desc="> 0 shares"
                )

        if low == "basic eps":
            eps_rows_by_ticker.setdefault(tkr, {})["basic"] = r
        elif low == "diluted eps":
            eps_rows_by_ticker.setdefault(tkr, {})["diluted"] = r

        if "employees" in low and unit in ("count", "thousands", "millions"):
            for ec in ("E", "F", "I", "J"):
                _check_numeric_bound(
                    ev, wb_name, "Financials", f"{ec}{r}", label, issues, strict_positive=True, bound_desc="> 0 headcount"
                )

        # Ratio & percentage scaling bounds (catches 100x unscaled % literals like 46.3 instead of 0.463)
        if unit == "%":
            pct_bounds: tuple[float, float, str] | None = None
            if "gross margin" in low:
                pct_bounds = (-1.0, 1.0, "[-100%, +100%] (decimal [-1.0, 1.0])")
            elif "operating margin" in low:
                pct_bounds = (-2.0, 1.0, "[-200%, +100%] (decimal [-2.0, 1.0])")
            elif "effective tax rate" in low:
                pct_bounds = (-1.0, 1.0, "[-100%, +100%] (decimal [-1.0, 1.0])")
            elif "stock-based compensation" in low:
                pct_bounds = (0.0, 0.5, "[0%, +50%] (decimal [0.0, 0.5])")
            elif "mix" in low:
                pct_bounds = (0.0, 1.0, "[0%, 100%] (decimal [0.0, 1.0])")
            if pct_bounds is not None:
                lo_b, hi_b, b_txt = pct_bounds
                for pc in ("E", "F", "I", "J"):
                    _check_numeric_bound(
                        ev,
                        wb_name,
                        "Financials",
                        f"{pc}{r}",
                        label,
                        issues,
                        low_bound=lo_b,
                        high_bound=hi_b,
                        bound_desc=b_txt,
                    )

        # 2. Negative-expense YoY % sign inversion & zero-crossing sign-flip guard checks
        _check_negative_expense_yoy_cell(ws, ev, wb_name, "Financials", r, "E", "F", "H", label, issues, fix=fix)
        _check_negative_expense_yoy_cell(ws, ev, wb_name, "Financials", r, "I", "J", "K", label, issues, fix=fix)
        _check_sign_flip_yoy_cell(ws, ev, wb_name, "Financials", r, "E", "F", "H", label, issues, fix=fix)
        _check_sign_flip_yoy_cell(ws, ev, wb_name, "Financials", r, "I", "J", "K", label, issues, fix=fix)

        # 3. TTM KPI placed in 3M Current Quarter column with quarterly Period Scope
        if ("-- ttm" in low or "trailing twelve months" in low) and isinstance(e_val, (int, float)):
            if "ttm" not in scope.lower():
                issues.append(
                    AuditIssue(
                        rule_id="R1_PERIOD_SCOPE_MISMATCH",
                        brief_rule=1,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Financials!E{r}:L{r}",
                        message=f"12-month TTM metric '{label}' placed in Current Quarter (Col E) with quarterly Period Scope '{scope}'.",
                        actual_value=f"E{r}={e_val}, Scope='{scope}'",
                        expected_value="Place TTM cash flows on Cash Flow tab or label Period Scope as 'TTM_12M'",
                        auto_fixed=fix,
                        fix_action="Updated Period Scope label to explicitly state TTM (12M)." if fix else None,
                    )
                )
                if fix:
                    ws.cell(row=r, column=12, value=f"TTM Ended {scope} (12M)")

        # 4. YoY-only % KPI placed in Current Quarter (Col E) instead of YoY Change (%) (Col H)
        if ("y/y growth" in low or "yoy growth" in low) and unit == "%":
            h_raw = ws[f"H{r}"].value
            if isinstance(e_val, (int, float)) and (isinstance(h_raw, str) and h_raw.startswith("=") or h_raw is None):
                issues.append(
                    AuditIssue(
                        rule_id="R2_YOY_ONLY_MISPLACED",
                        brief_rule=2,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Financials!E{r}:H{r}",
                        message=f"YoY-only growth KPI '{label}' places {e_val:.1%} in Current Quarter (E{r}) instead of YoY Change (%) (H{r}).",
                        actual_value=f"E{r}={e_val}, H{r}={h_raw}",
                        expected_value=f"E{r}=blank (undisclosed base), H{r}={e_val:.1%}",
                        auto_fixed=fix,
                        fix_action=f"Moved {e_val:.1%} from E{r} to H{r} and cleared broken YoY-of-YoY formula." if fix else None,
                    )
                )
                if fix:
                    orig_cell = ws[f"E{r}"]
                    h_cell = ws[f"H{r}"]
                    h_cell.value = orig_cell.value
                    h_cell.number_format = "0.0%"
                    h_cell.font = Font(name="Calibri", size=10, color="0000FF")
                    if orig_cell.comment:
                        h_cell.comment = copy.copy(orig_cell.comment)
                    orig_cell.value = None
                    orig_cell.comment = None
                    ws.cell(row=r, column=12, value=f"{scope} (YoY % only; base volume undisclosed)")

        # 5. Constant-Currency (Ex-FX) row completeness (Rule 2)
        if "constant currency" in low or "ex-fx" in low:
            h_v = ev.eval_cell(f"H{r}")
            k_v = ev.eval_cell(f"K{r}")
            if isinstance(h_v, (int, float)) and k_v in (None, "") and e_val in (None, ""):
                issues.append(
                    AuditIssue(
                        rule_id="R2_EX_FX_INCOMPLETE",
                        brief_rule=2,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Financials!E{r}:K{r}",
                        message=f"'{label}' shows Q4 YoY % ({h_v:.1%}) only, omitting cumulative ex-FX % and disclosed FX $ impact / derivable constant-currency value.",
                        actual_value=f"H{r}={h_v:.1%}, E{r}=blank, K{r}=blank",
                        expected_value="Include cumulative ex-FX % plus disclosed FX $ impact and derivable constant-currency sales/operating income",
                    )
                )

        # 6. Rounded $B single-period KPI inside $M Financials sheet when comparative $M exists
        if unit == "$B" and f_val is None and "repurchased" in low:
            issues.append(
                AuditIssue(
                    rule_id="R1_UNIT_INCONSISTENCY",
                    brief_rule=1,
                    severity="WARNING",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"Financials!D{r}:F{r}",
                    message=f"'{label}' uses rounded $B ({e_val}) without prior-year comparative inside a $M sheet.",
                    actual_value=f"Unit=$B, E{r}={e_val}, F{r}=None",
                    expected_value="Use exact $M multi-period statement figures with prior-year comparative",
                )
            )

    # Check P&L Pre-Tax -> Tax -> Equity-Method -> Net Income waterfall completeness per ticker
    for tkr, anchors in pnl_by_ticker.items():
        if {"pretax", "tax", "net_income"}.issubset(anchors):
            r_pt, r_tx, r_ni = anchors["pretax"], anchors["tax"], anchors["net_income"]
            r_eq = anchors.get("equity_method")
            for col_l, period_desc in (("E", "Current Quarter"), ("I", "Cumulative")):
                pt_v = ev.eval_cell(f"{col_l}{r_pt}")
                tx_v = ev.eval_cell(f"{col_l}{r_tx}")
                ni_v = ev.eval_cell(f"{col_l}{r_ni}")
                eq_v = ev.eval_cell(f"{col_l}{r_eq}") if r_eq else 0.0
                if all(isinstance(x, (int, float)) for x in (pt_v, tx_v, ni_v)):
                    eq_n = float(eq_v) if isinstance(eq_v, (int, float)) else 0.0
                    # Tax can be stored as negative (add) or positive expense (subtract)
                    cand_neg = float(pt_v) + float(tx_v) + eq_n
                    cand_pos = float(pt_v) - float(tx_v) + eq_n
                    gap = min(abs(cand_neg - float(ni_v)), abs(cand_pos - float(ni_v)))
                    if gap > 1.5:
                        issues.append(
                            AuditIssue(
                                rule_id="R1_PNL_WATERFALL_GAP",
                                brief_rule=1,
                                severity="ERROR",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"Financials!{col_l}{r_pt}:{col_l}{r_ni}",
                                message=(
                                    f"{tkr} {period_desc} P&L waterfall gap of ${gap:,.0f}M between Pre-Tax ({pt_v:,.0f}), "
                                    f"Tax ({tx_v:,.0f}), and Net Income ({ni_v:,.0f}) — disclosed line omitted (e.g., Equity-method activity)."
                                ),
                                actual_value=f"PreTax±Tax={cand_neg if abs(cand_neg - float(ni_v)) < abs(cand_pos - float(ni_v)) else cand_pos:,.0f}",
                                expected_value=f"Net Income={ni_v:,.0f}",
                            )
                        )

    # Check share dilution & EPS ordering invariants per ticker (when Net Income > 0: Diluted Shares >= Basic Shares, Diluted EPS <= Basic EPS)
    for tkr, sh_map in share_rows_by_ticker.items():
        r_ni = pnl_by_ticker.get(tkr, {}).get("net_income")
        for u in ("millions", "thousands"):
            r_bs = sh_map.get(("basic", u))
            r_ds = sh_map.get(("diluted", u))
            if r_bs and r_ds:
                for col_l in ("E", "F", "I", "J"):
                    ni_v = ev.eval_cell(f"{col_l}{r_ni}") if r_ni else 1.0
                    bs_v = ev.eval_cell(f"{col_l}{r_bs}")
                    ds_v = ev.eval_cell(f"{col_l}{r_ds}")
                    if (
                        isinstance(bs_v, (int, float))
                        and isinstance(ds_v, (int, float))
                        and (not isinstance(ni_v, (int, float)) or ni_v > 0)
                        and float(ds_v) + 1e-6 < float(bs_v)
                    ):
                        issues.append(
                            AuditIssue(
                                rule_id="R1_BOUNDS_VIOLATION",
                                brief_rule=1,
                                severity="ERROR",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"Financials!{col_l}{r_ds}",
                                message=f"{tkr} Diluted Shares ({ds_v:,.3f} {u}) < Basic Shares ({bs_v:,.3f} {u}) while Net Income > 0.",
                                actual_value=f"Diluted={ds_v:g} < Basic={bs_v:g}",
                                expected_value=f"Diluted Shares >= Basic Shares ({bs_v:g})",
                            )
                        )
    for tkr, eps_map in eps_rows_by_ticker.items():
        r_ni = pnl_by_ticker.get(tkr, {}).get("net_income")
        r_beps, r_deps = eps_map.get("basic"), eps_map.get("diluted")
        if r_beps and r_deps:
            for col_l in ("E", "F", "I", "J"):
                ni_v = ev.eval_cell(f"{col_l}{r_ni}") if r_ni else 1.0
                beps_v = ev.eval_cell(f"{col_l}{r_beps}")
                deps_v = ev.eval_cell(f"{col_l}{r_deps}")
                if (
                    isinstance(beps_v, (int, float))
                    and isinstance(deps_v, (int, float))
                    and (not isinstance(ni_v, (int, float)) or ni_v > 0)
                    and float(deps_v) > float(beps_v) + 0.01 + 1e-6
                ):
                    issues.append(
                        AuditIssue(
                            rule_id="R1_BOUNDS_VIOLATION",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Financials!{col_l}{r_deps}",
                            message=f"{tkr} Diluted EPS ({deps_v:.2f}) exceeds Basic EPS ({beps_v:.2f}) while Net Income > 0.",
                            actual_value=f"Diluted EPS={deps_v:.2f} > Basic EPS={beps_v:.2f}",
                            expected_value=f"Diluted EPS <= Basic EPS ({beps_v:.2f})",
                        )
                    )

    # Check cross-issuer share unit & tax sign consistency on Master workbook
    all_share_units = set().union(*share_units_seen.values()) if share_units_seen else set()
    if len(all_share_units) > 1:
        detail = {t: sorted(u) for t, u in share_units_seen.items()}
        issues.append(
            AuditIssue(
                rule_id="R1_UNIT_INCONSISTENCY",
                brief_rule=1,
                severity="WARNING",
                target="workbook",
                workbook_name=wb_name,
                location="Financials!D:J (weighted-average share rows)",
                message=f"Share-count rows mix units within the same numeric columns: {detail}.",
                actual_value=str(detail),
                expected_value="One share-count unit per sheet (e.g., millions only; move as-reported thousands to Notes)",
            )
        )
    if len(tax_signs_seen) > 1 and (min(tax_signs_seen.values()) < 0 < max(tax_signs_seen.values())):
        issues.append(
            AuditIssue(
                rule_id="R1_EXPENSE_SIGN_INVERSION",
                brief_rule=1,
                severity="WARNING",
                target="workbook",
                workbook_name=wb_name,
                location="Financials!E19:E65",
                message=f"Cross-issuer Provision for Income Taxes uses opposite sign conventions: {tax_signs_seen}.",
                actual_value=str(tax_signs_seen),
                expected_value="Consistent positive tax-expense sign convention across issuers",
            )
        )


def _find_header_col(ws: Worksheet, *substrings: str, default: str) -> str:
    """Resolve column letter from Row 4 header text matching any candidate substring."""
    for c in range(1, ws.max_column + 1):
        hdr = str(ws.cell(row=4, column=c).value or "").strip().lower()
        if any(sub in hdr for sub in substrings):
            return get_column_letter(c)
    return default


def _audit_segments_sheet(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    headers = [str(ws.cell(row=4, column=c).value or "") for c in range(1, ws.max_column + 1)]
    has_cum_cols = any("cum" in h.lower() or "fy" in h.lower() or "9m" in h.lower() for h in headers)
    if not has_cum_cols:
        issues.append(
            AuditIssue(
                rule_id="R1_ASYMMETRIC_TAB_PERIODS",
                brief_rule=1,
                severity="WARNING",
                target="workbook",
                workbook_name=wb_name,
                location="Segments!A4:M4",
                message="Segments sheet only renders Current Quarter vs. Prior Quarter, omitting disclosed Cumulative (FY / 9M) segment & category columns.",
                actual_value=", ".join(h for h in headers if h),
                expected_value="Include Cumulative (FY / 9M) Net Sales and Operating Income comparative columns",
            )
        )

    mix_col = _find_header_col(ws, "sales mix", default="H")
    q_margin_col = _find_header_col(ws, "op. margin", default="L")
    cum_sales_col = _find_header_col(ws, "cum net sales", default="N")
    cum_psales_col = _find_header_col(ws, "prior cum net sales", default="O")
    cum_syoy_col = _find_header_col(ws, "cum sales yoy", default="P")
    cum_op_col = _find_header_col(ws, "cum op. income", default="Q")
    cum_pop_col = _find_header_col(ws, "prior cum op. income", default="R")
    cum_yoy_col = _find_header_col(ws, "cum op. inc yoy", default="S")
    cum_margin_col = _find_header_col(ws, "cum op. margin", default="T")

    subtotal_mix_labels = {
        "total reportable segments (pre-corporate reconciliation)",
        "total consolidated (sum of reportable segments)",
        "consolidated total (reconciled segment bridge)",
        "total disaggregated net sales",
    }

    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "").strip()
        label = str(ws.cell(row=r, column=3).value or "").strip()
        if not tkr or not label:
            continue
        low = label.lower()

        _check_negative_expense_yoy_cell(ws, ev, wb_name, "Segments", r, "I", "J", "K", label, issues, fix=fix)
        _check_sign_flip_yoy_cell(ws, ev, wb_name, "Segments", r, "E", "F", "G", label, issues, fix=fix)
        _check_sign_flip_yoy_cell(ws, ev, wb_name, "Segments", r, "I", "J", "K", label, issues, fix=fix)
        if has_cum_cols:
            _check_negative_expense_yoy_cell(
                ws, ev, wb_name, "Segments", r, cum_op_col, cum_pop_col, cum_yoy_col, label, issues, fix=fix
            )
            _check_sign_flip_yoy_cell(
                ws, ev, wb_name, "Segments", r, cum_sales_col, cum_psales_col, cum_syoy_col, label, issues, fix=fix
            )
            _check_sign_flip_yoy_cell(
                ws, ev, wb_name, "Segments", r, cum_op_col, cum_pop_col, cum_yoy_col, label, issues, fix=fix
            )

        # Sales Mix (%) bounds: subtotals must sum to 100.0% +/- 0.5%; individual segments in [0%, 100%]
        if low in subtotal_mix_labels:
            _check_numeric_bound(
                ev,
                wb_name,
                "Segments",
                f"{mix_col}{r}",
                label,
                issues,
                low_bound=0.995,
                high_bound=1.005,
                bound_desc="100.0% +/- 0.5% (decimal [0.995, 1.005])",
            )
        else:
            _check_numeric_bound(
                ev,
                wb_name,
                "Segments",
                f"{mix_col}{r}",
                label,
                issues,
                low_bound=0.0,
                high_bound=1.0,
                bound_desc="[0%, 100%] (decimal [0.0, 1.0])",
            )

        # Segment Operating Margin (%) plausibility bounds
        _check_numeric_bound(
            ev,
            wb_name,
            "Segments",
            f"{q_margin_col}{r}",
            label,
            issues,
            low_bound=-2.0,
            high_bound=1.0,
            bound_desc="[-200%, +100%] (decimal [-2.0, 1.0])",
        )
        if has_cum_cols:
            _check_numeric_bound(
                ev,
                wb_name,
                "Segments",
                f"{cum_margin_col}{r}",
                label,
                issues,
                low_bound=-2.0,
                high_bound=1.0,
                bound_desc="[-200%, +100%] (decimal [-2.0, 1.0])",
            )


def _audit_cash_flow_sheet(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    # Map column positions dynamically from Row 4 headers so both 11-col legacy and 12-col layouts work
    q_cur_col = _find_header_col(ws, "current quarter", default="E")
    q_pri_col = _find_header_col(ws, "prior quarter", default="F")
    q_yoy_col = _find_header_col(ws, "3m yoy", default="G")
    cum_cur_col = _find_header_col(ws, "cumulative (fy", default="G")
    cum_pri_col = _find_header_col(ws, "prior cumulative", default="H")
    cum_yoy_col = _find_header_col(ws, "cum yoy", "comparative change", default="I")
    scope_col = _find_header_col(ws, "period / gaap scope", default="J")
    scope_col_idx = column_index_from_string(scope_col)
    cum_yoy_hdr = str(ws[f"{cum_yoy_col}4"].value or "").strip().lower()

    has_3m_yoy_col = any("3m yoy" in str(ws.cell(row=4, column=c).value or "").lower() for c in range(1, ws.max_column + 1))

    rows_by_ticker: dict[str, dict[str, int]] = {}
    active_banner_chg_label = ""
    has_any_3m_values = False

    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "").strip()
        label = str(ws.cell(row=r, column=3).value or "").strip()
        if not tkr:
            banner_j = str(ws[f"{cum_yoy_col}{r}"].value or "").strip()
            if banner_j:
                active_banner_chg_label = banner_j
            continue
        if not label:
            continue

        if isinstance(ev.eval_cell(f"{q_cur_col}{r}"), (int, float)):
            has_any_3m_values = True

        low = label.lower()
        _check_sign_flip_yoy_cell(
            ws, ev, wb_name, "Cash Flow", r, cum_cur_col, cum_pri_col, cum_yoy_col, label, issues, fix=fix
        )
        if has_3m_yoy_col:
            _check_sign_flip_yoy_cell(
                ws, ev, wb_name, "Cash Flow", r, q_cur_col, q_pri_col, q_yoy_col, label, issues, fix=fix
            )
        if low.startswith("gross capex"):
            for cap_c in (q_cur_col, q_pri_col, cum_cur_col, cum_pri_col):
                _check_numeric_bound(
                    ev,
                    wb_name,
                    "Cash Flow",
                    f"{cap_c}{r}",
                    label,
                    issues,
                    low_bound=0.0,
                    bound_desc=">= 0 (Gross CapEx magnitude convention)",
                )
        t_map = rows_by_ticker.setdefault(tkr, {})
        if low.startswith("operating cash flow"):
            t_map["ocf"] = r
        elif low.startswith("gross capex"):
            t_map["gross_capex"] = r
        elif low.startswith("proceeds from property"):
            t_map["proceeds"] = r
        elif low.startswith("net capex"):
            t_map["net_capex"] = r
        elif low.startswith("free cash flow — derived"):
            t_map["derived_fcf"] = r
        elif low == "disclosed free cash flow -- ttm":
            t_map["disclosed_fcf"] = r
        elif low.startswith("cfs ending cash"):
            t_map["cfs_cash"] = r
        elif low.startswith("balance sheet cash & cash equivalents"):
            t_map["bs_cash"] = r
        elif low.startswith("implied restricted cash"):
            t_map["restricted_cash"] = r

        # Flag 9M Form 10-Q Balance Sheet delta ONLY if header strictly calls it "YoY (%)" without a 9M banner override
        scope_txt = str(ws.cell(row=r, column=scope_col_idx).value or "")
        if ("2023-09-30" in scope_txt or "9m change" in scope_txt.lower()) and "yoy" in cum_yoy_hdr and "comparative" not in cum_yoy_hdr:
            if "9m change" not in active_banner_chg_label.lower():
                yoy_raw = ws[f"{cum_yoy_col}{r}"].value
                pri_v = ev.eval_cell(f"{cum_pri_col}{r}")
                if isinstance(yoy_raw, str) and yoy_raw.startswith("=") and isinstance(pri_v, (int, float)):
                    issues.append(
                        AuditIssue(
                            rule_id="R1_PERIOD_SCOPE_MISMATCH",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Cash Flow!{cum_yoy_col}{r}",
                            message=f"Form 10-Q Balance Sheet row '{label}' compares against prior FY-end (9M delta) under a 'Cum YoY (%)' column header.",
                            actual_value=yoy_raw,
                            expected_value="Relabel column as 'Comparative Change (%)' / '9M Change' or leave YoY (%) blank",
                            auto_fixed=fix,
                            fix_action=f"Cleared misleading YoY % formula on 9M Balance Sheet row {cum_yoy_col}{r}." if fix else None,
                        )
                    )
                    if fix:
                        ws[f"{cum_yoy_col}{r}"].value = None

    if has_any_3m_values and not has_3m_yoy_col:
        issues.append(
            AuditIssue(
                rule_id="R1_ASYMMETRIC_TAB_PERIODS",
                brief_rule=1,
                severity="WARNING",
                target="workbook",
                workbook_name=wb_name,
                location="Cash Flow!E4:I4",
                message="Cash Flow sheet populates 3M quarterly cash flows without a '3M YoY (%)' comparative change column.",
                actual_value="Missing 3M YoY (%) column",
                expected_value="Include '3M YoY (%)' alongside 'Cum / Comparative Change (%)'",
            )
        )

    for tkr, rmap in rows_by_ticker.items():
        # Verify Restricted Cash ASC 230 bridge formula on Cash Flow
        if {"cfs_cash", "bs_cash", "restricted_cash"}.issubset(rmap):
            cfs_v = ev.eval_cell(f"{cum_cur_col}{rmap['cfs_cash']}")
            bs_v = ev.eval_cell(f"{cum_cur_col}{rmap['bs_cash']}")
            rc_v = ev.eval_cell(f"{cum_cur_col}{rmap['restricted_cash']}")
            if all(isinstance(x, (int, float)) for x in (cfs_v, bs_v, rc_v)):
                if abs((float(cfs_v) - float(bs_v)) - float(rc_v)) > 1.0:
                    issues.append(
                        AuditIssue(
                            rule_id="R1_RESTRICTED_CASH_BRIDGE",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Cash Flow!{cum_cur_col}{rmap['restricted_cash']}",
                            message=f"{tkr} Implied Restricted Cash ({rc_v:,.0f}) != CFS Ending Cash ({cfs_v:,.0f}) - BS Cash ({bs_v:,.0f}).",
                            actual_value=f"{rc_v:,.0f}",
                            expected_value=f"{float(cfs_v) - float(bs_v):,.0f}",
                        )
                    )

        # 1. Check Derived Cumulative FCF vs. Disclosed TTM FCF across BOTH current and prior periods!
        if {"ocf", "gross_capex", "net_capex", "derived_fcf"}.issubset(rmap):
            r_ocf = rmap["ocf"]
            r_gcap = rmap["gross_capex"]
            r_proc = rmap.get("proceeds")
            r_ncap = rmap["net_capex"]
            r_dfcf = rmap["derived_fcf"]
            r_disc = rmap.get("disclosed_fcf")

            # Check Prior Quarter (3M) completeness when Prior Quarter OCF & Gross CapEx exist
            pq_ocf = ev.eval_cell(f"{q_pri_col}{r_ocf}")
            pq_gcap = ev.eval_cell(f"{q_pri_col}{r_gcap}")
            pq_ncap = ev.eval_cell(f"{q_pri_col}{r_ncap}")
            pq_dfcf = ev.eval_cell(f"{q_pri_col}{r_dfcf}")
            if isinstance(pq_ocf, (int, float)) and isinstance(pq_gcap, (int, float)):
                if pq_ncap in (None, "") or pq_dfcf in (None, ""):
                    issues.append(
                        AuditIssue(
                            rule_id="R1_FCF_PRIOR_MISMATCH",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Cash Flow!{q_pri_col}{r_ncap}:{q_pri_col}{r_dfcf}",
                            message=f"{tkr} Prior Quarter (3M) OCF ({pq_ocf:,.0f}) and Gross CapEx ({pq_gcap:,.0f}) are populated, but Prior Quarter Net CapEx / Derived FCF are blank.",
                            actual_value=f"NetCapEx={pq_ncap}, DerivedFCF={pq_dfcf}",
                            expected_value="Live Excel formulas for Prior Quarter Net CapEx and Derived FCF",
                            auto_fixed=fix,
                            fix_action="Populated Prior Quarter Net CapEx and Derived FCF formulas." if fix else None,
                        )
                    )
                    if fix:
                        if r_proc:
                            ws[f"{q_pri_col}{r_ncap}"].value = (
                                f'=IF(ISBLANK({q_pri_col}{r_gcap}),"",{q_pri_col}{r_gcap}-IF(ISNUMBER({q_pri_col}{r_proc}),{q_pri_col}{r_proc},0))'
                            )
                        else:
                            ws[f"{q_pri_col}{r_ncap}"].value = f'=IF(ISBLANK({q_pri_col}{r_gcap}),"",{q_pri_col}{r_gcap})'
                        ws[f"{q_pri_col}{r_ncap}"].number_format = '#,##0;(#,##0);"-"'
                        ws[f"{q_pri_col}{r_ncap}"].font = Font(name="Calibri", size=10, color="000000")
                        ws[f"{q_pri_col}{r_dfcf}"].value = (
                            f'=IF(OR(ISBLANK({q_pri_col}{r_ocf}),ISBLANK({q_pri_col}{r_ncap})),"",{q_pri_col}{r_ocf}-{q_pri_col}{r_ncap})'
                        )
                        ws[f"{q_pri_col}{r_dfcf}"].number_format = '#,##0;(#,##0);"-"'
                        ws[f"{q_pri_col}{r_dfcf}"].font = Font(name="Calibri", size=10, bold=True, color="000000")

            # Check Current & Prior Cumulative Derived FCF vs. Disclosed TTM FCF
            if r_disc is not None:
                cur_dfcf = ev.eval_cell(f"{cum_cur_col}{r_dfcf}")
                cur_disc = ev.eval_cell(f"{cum_cur_col}{r_disc}")
                if (
                    isinstance(cur_dfcf, (int, float))
                    and isinstance(cur_disc, (int, float))
                    and abs(float(cur_dfcf) - float(cur_disc)) > 1.5
                ):
                    issues.append(
                        AuditIssue(
                            rule_id="R1_FCF_PRIOR_MISMATCH",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Cash Flow!{cum_cur_col}{r_dfcf}",
                            message=f"{tkr} Current Cumulative Derived FCF ({cur_dfcf:,.0f}) != Disclosed TTM FCF ({cur_disc:,.0f}).",
                            actual_value=f"{cur_dfcf:,.0f}",
                            expected_value=f"{cur_disc:,.0f}",
                        )
                    )

                pc_dfcf = ev.eval_cell(f"{cum_pri_col}{r_dfcf}")
                pc_disc = ev.eval_cell(f"{cum_pri_col}{r_disc}")
                pc_ocf = ev.eval_cell(f"{cum_pri_col}{r_ocf}")
                pc_gcap = ev.eval_cell(f"{cum_pri_col}{r_gcap}")
                if (
                    isinstance(pc_dfcf, (int, float))
                    and isinstance(pc_disc, (int, float))
                    and abs(float(pc_dfcf) - float(pc_disc)) > 1.5
                ):
                    diff = abs(float(pc_dfcf) - float(pc_disc))
                    can_fix = bool(
                        fix
                        and r_proc is not None
                        and isinstance(pc_ocf, (int, float))
                        and isinstance(pc_gcap, (int, float))
                    )
                    issues.append(
                        AuditIssue(
                            rule_id="R1_FCF_PRIOR_MISMATCH",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Cash Flow!{cum_pri_col}{r_ncap}:{cum_pri_col}{r_dfcf}",
                            message=(
                                f"{tkr} Prior Cumulative Derived FCF ({pc_dfcf:,.0f}) disagrees with Disclosed Prior TTM FCF "
                                f"({pc_disc:,.0f}) by ${diff:,.0f}M due to omitted prior PPE proceeds in Net CapEx."
                            ),
                            actual_value=f"{pc_dfcf:,.0f}",
                            expected_value=f"{pc_disc:,.0f}",
                            auto_fixed=can_fix,
                            fix_action=(
                                f"Recovered prior PPE proceeds ({int(round(float(pc_gcap) - (float(pc_ocf) - float(pc_disc))))}) "
                                f"and updated {cum_pri_col}{r_ncap} Net CapEx formula to subtract {cum_pri_col}{r_proc}."
                                if can_fix
                                else None
                            ),
                        )
                    )
                    if can_fix and r_proc is not None:
                        implied_proc = int(round(float(pc_gcap) - (float(pc_ocf) - float(pc_disc))))
                        p_cell = ws[f"{cum_pri_col}{r_proc}"]
                        if p_cell.value is None:
                            p_cell.value = implied_proc
                            p_cell.number_format = '#,##0;(#,##0);"-"'
                            p_cell.font = Font(name="Calibri", size=10, color="0000FF")
                            p_cell.alignment = Alignment(horizontal="right", vertical="center")
                        ws[f"{cum_pri_col}{r_ncap}"].value = (
                            f'=IF(ISBLANK({cum_pri_col}{r_gcap}),"",'
                            f"{cum_pri_col}{r_gcap}-IF(ISNUMBER({cum_pri_col}{r_proc}),{cum_pri_col}{r_proc},0))"
                        )


def _audit_cross_sheet_reconciliation(
    ws_fin: Worksheet,
    ev_fin: ExcelSheetEvaluator,
    ws_seg: Worksheet,
    ev_seg: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Verify rendered `Segments` totals reconcile to rendered `Financials` P&L totals per ticker."""
    fin_totals: dict[str, dict[str, Any]] = {}
    for r in range(5, ws_fin.max_row + 1):
        tkr = str(ws_fin.cell(row=r, column=2).value or "").strip()
        lbl = str(ws_fin.cell(row=r, column=3).value or "").strip().lower()
        if not tkr or not lbl:
            continue
        d = fin_totals.setdefault(tkr, {})
        if lbl == "total net sales":
            d["q_rev"] = ev_fin.eval_cell(f"E{r}")
            d["cum_rev"] = ev_fin.eval_cell(f"I{r}")
        elif lbl == "operating income":
            d["q_opinc"] = ev_fin.eval_cell(f"E{r}")
            d["cum_opinc"] = ev_fin.eval_cell(f"I{r}")

    has_cum_seg = any(
        "cum net sales" in str(ws_seg.cell(row=4, column=c).value or "").lower()
        for c in range(1, ws_seg.max_column + 1)
    )
    cum_sales_col = _find_header_col(ws_seg, "cum net sales", default="N")
    cum_op_col = _find_header_col(ws_seg, "cum op. income", default="Q")

    for r in range(5, ws_seg.max_row + 1):
        tkr = str(ws_seg.cell(row=r, column=2).value or "").strip()
        lbl = str(ws_seg.cell(row=r, column=3).value or "").strip().lower()
        if not tkr or tkr not in fin_totals:
            continue
        f_ref = fin_totals[tkr]
        if lbl in (
            "total consolidated (sum of reportable segments)",
            "consolidated total (reconciled segment bridge)",
            "total disaggregated net sales",
        ):
            seg_q_rev = ev_seg.eval_cell(f"E{r}")
            if isinstance(seg_q_rev, (int, float)) and isinstance(f_ref.get("q_rev"), (int, float)):
                if abs(float(seg_q_rev) - float(f_ref["q_rev"])) > 1.5:
                    issues.append(
                        AuditIssue(
                            rule_id="R1_CROSS_SHEET_TIEOUT",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Segments!E{r}",
                            message=f"{tkr} Segments '{lbl}' Q Net Sales ({seg_q_rev:,.0f}) != Financials Total Net Sales ({f_ref['q_rev']:,.0f}).",
                            actual_value=f"{seg_q_rev:,.0f}",
                            expected_value=f"{f_ref['q_rev']:,.0f}",
                        )
                    )
            if has_cum_seg:
                seg_c_rev = ev_seg.eval_cell(f"{cum_sales_col}{r}")
                if isinstance(seg_c_rev, (int, float)) and isinstance(f_ref.get("cum_rev"), (int, float)):
                    if abs(float(seg_c_rev) - float(f_ref["cum_rev"])) > 1.5:
                        issues.append(
                            AuditIssue(
                                rule_id="R1_CROSS_SHEET_TIEOUT",
                                brief_rule=1,
                                severity="ERROR",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"Segments!{cum_sales_col}{r}",
                                message=f"{tkr} Segments '{lbl}' Cum Net Sales ({seg_c_rev:,.0f}) != Financials Cum Net Sales ({f_ref['cum_rev']:,.0f}).",
                                actual_value=f"{seg_c_rev:,.0f}",
                                expected_value=f"{f_ref['cum_rev']:,.0f}",
                            )
                        )

        if lbl in (
            "total consolidated (sum of reportable segments)",
            "consolidated total (reconciled segment bridge)",
        ):
            seg_q_op = ev_seg.eval_cell(f"I{r}")
            if isinstance(seg_q_op, (int, float)) and isinstance(f_ref.get("q_opinc"), (int, float)):
                if abs(float(seg_q_op) - float(f_ref["q_opinc"])) > 1.5:
                    issues.append(
                        AuditIssue(
                            rule_id="R1_CROSS_SHEET_TIEOUT",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Segments!I{r}",
                            message=f"{tkr} Segments '{lbl}' Q Op. Income ({seg_q_op:,.0f}) != Financials Operating Income ({f_ref['q_opinc']:,.0f}).",
                            actual_value=f"{seg_q_op:,.0f}",
                            expected_value=f"{f_ref['q_opinc']:,.0f}",
                        )
                    )
            if has_cum_seg:
                seg_c_op = ev_seg.eval_cell(f"{cum_op_col}{r}")
                if isinstance(seg_c_op, (int, float)) and isinstance(f_ref.get("cum_opinc"), (int, float)):
                    if abs(float(seg_c_op) - float(f_ref["cum_opinc"])) > 1.5:
                        issues.append(
                            AuditIssue(
                                rule_id="R1_CROSS_SHEET_TIEOUT",
                                brief_rule=1,
                                severity="ERROR",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"Segments!{cum_op_col}{r}",
                                message=f"{tkr} Segments '{lbl}' Cum Op. Income ({seg_c_op:,.0f}) != Financials Cum Operating Income ({f_ref['cum_opinc']:,.0f}).",
                                actual_value=f"{seg_c_op:,.0f}",
                                expected_value=f"{f_ref['cum_opinc']:,.0f}",
                            )
                        )


def _audit_guidance_sheet(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
    *,
    fix: bool,
) -> None:
    # 0. Non-outlook items on the Guidance tab (accounting-standard adoption dates etc.)
    for r in range(5, ws.max_row + 1):
        lbl = str(ws.cell(row=r, column=3).value or "")
        txt = str(ws.cell(row=r, column=5).value or "")
        if re.search(r"accounting standard|\bASU\s?\d{4}-\d{2}\b", f"{lbl} {txt}", re.IGNORECASE):
            issues.append(
                AuditIssue(
                    rule_id="R3_GUIDANCE_SCOPE",
                    brief_rule=3,
                    severity="WARNING",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"Guidance!C{r}:E{r}",
                    message="Accounting-standard adoption item placed on Guidance tab; it is not forward guidance or outlook.",
                    actual_value=(txt or lbl)[:140],
                    expected_value="Move to Notes (accounting policies) or omit",
                )
            )

    # 1. Check for merged prose placeholder spanning numeric columns (Rule 4 dirty omission)
    merged_Snapshot = list(ws.merged_cells.ranges)
    for m_rng in merged_Snapshot:
        if m_rng.min_row >= 5 and m_rng.min_col <= 6 and m_rng.max_col >= 8:
            top_val = str(ws.cell(row=m_rng.min_row, column=m_rng.min_col).value or "")
            d_val = str(ws.cell(row=m_rng.min_row, column=4).value or "")
            if "omitted" in d_val.lower() or "not disclosed" in top_val.lower():
                r_idx = m_rng.min_row
                issues.append(
                    AuditIssue(
                        rule_id="R4_DIRTY_OMISSION_PLACEHOLDER",
                        brief_rule=4,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Guidance!{m_rng.coord}",
                        message="Missing quantitative guidance injected a merged prose string across numeric bound columns with 'Derived / Formula' citation.",
                        actual_value=top_val,
                        expected_value="Omit row or leave numeric Low/High/Midpoint cells blank without merged text",
                        auto_fixed=fix,
                        fix_action=f"Unmerged {m_rng.coord} and cleared prose placeholder from numeric columns." if fix else None,
                    )
                )
                if fix:
                    ws.unmerge_cells(str(m_rng))
                    for col_i in range(1, ws.max_column + 1):
                        ws.cell(row=r_idx, column=col_i).value = None

    # 2. Check Guidance Range Ordering (Low <= High), Midpoint Formula (=AVERAGE(Low, High)), and Prior Benchmark
    for r in range(5, ws.max_row + 1):
        raw_label = str(ws.cell(row=r, column=3).value or "").strip()
        label = raw_label.lower()
        low_v = ev.eval_cell(f"F{r}")
        high_v = ev.eval_cell(f"G{r}")
        mid_v = ev.eval_cell(f"H{r}")

        if (
            isinstance(low_v, (int, float))
            and isinstance(high_v, (int, float))
            and not isinstance(low_v, bool)
            and not isinstance(high_v, bool)
        ):
            if float(low_v) > float(high_v) + 1e-9:
                issues.append(
                    AuditIssue(
                        rule_id="R1_BOUNDS_VIOLATION",
                        brief_rule=1,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Guidance!F{r}:G{r}",
                        message=f"Guidance row '{raw_label}' has Low Bound ({low_v:g}) > High Bound ({high_v:g}).",
                        actual_value=f"Low={low_v:g}, High={high_v:g}",
                        expected_value="Low Bound <= High Bound",
                    )
                )
            else:
                expected_mid = (float(low_v) + float(high_v)) / 2.0
                if not isinstance(mid_v, (int, float)) or isinstance(mid_v, bool) or abs(float(mid_v) - expected_mid) > 1e-4:
                    new_mid_f = f"=AVERAGE(F{r},G{r})"
                    issues.append(
                        AuditIssue(
                            rule_id="R1_BOUNDS_VIOLATION",
                            brief_rule=1,
                            severity="ERROR",
                            target="workbook",
                            workbook_name=wb_name,
                            location=f"Guidance!H{r}",
                            message=(
                                f"Guidance row '{raw_label}' Midpoint ({mid_v}) != AVERAGE(Low={low_v:g}, High={high_v:g}) "
                                f"({expected_mid:g})."
                            ),
                            actual_value=str(mid_v),
                            expected_value=f"{expected_mid:g} ({new_mid_f})",
                            auto_fixed=fix,
                            fix_action=f"Reset Guidance!H{r} midpoint formula to {new_mid_f}." if fix else None,
                        )
                    )
                    if fix:
                        ws[f"H{r}"].value = new_mid_f
                        ws[f"H{r}"].font = Font(name="Calibri", size=10, bold=True, color="000000")

        if label == "net sales guidance range":
            bench_v = ws.cell(row=r, column=9).value
            if isinstance(low_v, (int, float)) and isinstance(bench_v, str) and not bench_v.startswith("="):
                issues.append(
                    AuditIssue(
                        rule_id="R2_GUIDANCE_BENCHMARK_MISSING",
                        brief_rule=2,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Guidance!I{r}",
                        message="Net Sales Guidance puts FX prose in Prior Benchmark column instead of disclosed prior-year Q1 Net Sales ($M), preventing YoY $ change derivation.",
                        actual_value=bench_v,
                        expected_value="Numeric prior-period Net Sales benchmark in $M (matching Operating Income Guidance row)",
                    )
                )


def _audit_bi_fact_feed_sheet(
    ws: Worksheet,
    ev: ExcelSheetEvaluator,
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Validate the machine-normalized `BI_Fact_Feed` tab and its `tbl_Verified_KPIs` Named Table."""
    if "tbl_Verified_KPIs" not in ws.tables:
        issues.append(
            AuditIssue(
                rule_id="R1_BI_FEED_SCHEMA",
                brief_rule=1,
                severity="ERROR",
                target="workbook",
                workbook_name=wb_name,
                location="BI_Fact_Feed!A1:N1",
                message="BI_Fact_Feed worksheet is missing OpenXML ListObject Named Table 'tbl_Verified_KPIs'.",
                actual_value=str(list(ws.tables.keys())),
                expected_value="tbl_Verified_KPIs",
            )
        )

    actual_headers = tuple(str(ws.cell(row=1, column=c).value or "").strip() for c in range(1, 15))
    if actual_headers != EXPECTED_BI_FEED_HEADERS:
        issues.append(
            AuditIssue(
                rule_id="R1_BI_FEED_SCHEMA",
                brief_rule=1,
                severity="ERROR",
                target="workbook",
                workbook_name=wb_name,
                location="BI_Fact_Feed!A1:N1",
                message="BI_Fact_Feed column headers do not match the 14-column star-schema contract.",
                actual_value=", ".join(actual_headers),
                expected_value=", ".join(EXPECTED_BI_FEED_HEADERS),
            )
        )
        return

    seen_keys: dict[tuple[str, str, str], int] = {}
    for r in range(2, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=1).value or "").strip().upper()
        scope = str(ws.cell(row=r, column=4).value or "").strip()
        metric_id = str(ws.cell(row=r, column=6).value or "").strip()
        if not tkr and not metric_id:
            continue

        pk = (tkr, scope, metric_id)
        if pk in seen_keys:
            issues.append(
                AuditIssue(
                    rule_id="R1_DUPLICATE_LINE_ITEM",
                    brief_rule=1,
                    severity="ERROR",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"BI_Fact_Feed!F{r}",
                    message=f"Duplicate BI_Fact_Feed primary key {pk} (already defined on row {seen_keys[pk]}).",
                    actual_value=str(pk),
                    expected_value="Unique (ticker, period_scope, metric_id)",
                )
            )
        else:
            seen_keys[pk] = r

        val_raw = ws.cell(row=r, column=7).value
        if not isinstance(val_raw, str) or not val_raw.startswith("=") or "!" not in val_raw:
            issues.append(
                AuditIssue(
                    rule_id="R1_FORMULA_ERROR",
                    brief_rule=1,
                    severity="ERROR",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"BI_Fact_Feed!G{r}",
                    message=f"BI_Fact_Feed value_millions for {metric_id} must be a live cross-sheet '=' formula.",
                    actual_value=str(val_raw),
                    expected_value="Cross-sheet formula (e.g., =Financials!E8)",
                )
            )
        else:
            eval_val = ev.eval_cell(f"G{r}")
            if isinstance(eval_val, str) and eval_val.startswith("#"):
                issues.append(
                    AuditIssue(
                        rule_id="R1_FORMULA_ERROR",
                        brief_rule=1,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"BI_Fact_Feed!G{r}",
                        message=f"Cross-sheet formula {val_raw} evaluated to {eval_val}.",
                        actual_value=str(eval_val),
                        expected_value="Numeric value",
                    )
                )

        audit_state = str(ws.cell(row=r, column=10).value or "").strip().upper()
        if audit_state not in VALID_BI_AUDIT_STATES:
            issues.append(
                AuditIssue(
                    rule_id="R1_BI_FEED_SCHEMA",
                    brief_rule=1,
                    severity="ERROR",
                    target="workbook",
                    workbook_name=wb_name,
                    location=f"BI_Fact_Feed!J{r}",
                    message=f"Invalid BI_Fact_Feed audit_state {audit_state!r}.",
                    actual_value=audit_state,
                    expected_value="PASS | DERIVED | EXPLAINED | FAIL",
                )
            )

        num_conf = ws.cell(row=r, column=11).value
        if isinstance(num_conf, (int, float)) and not isinstance(num_conf, bool):
            if not (0.0 <= float(num_conf) <= 1.0):
                issues.append(
                    AuditIssue(
                        rule_id="R1_PROVENANCE_BOUNDS",
                        brief_rule=1,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"BI_Fact_Feed!K{r}",
                        message=f"numerical_confidence {num_conf} outside [0.0, 1.0].",
                        actual_value=str(num_conf),
                        expected_value="[0.0, 1.0]",
                    )
                )

        bbox_str = ws.cell(row=r, column=13).value
        if isinstance(bbox_str, str) and bbox_str.strip():
            parts = [p.strip() for p in bbox_str.split(",")]
            valid_bbox = False
            if len(parts) == 4:
                try:
                    l_v, t_v, w_v, h_v = (float(x) for x in parts)
                    valid_bbox = (
                        0.0 <= l_v <= 1.0
                        and 0.0 <= t_v <= 1.0
                        and w_v > 0.0
                        and h_v > 0.0
                        and l_v + w_v <= 1.05
                        and t_v + h_v <= 1.05
                    )
                except ValueError:
                    valid_bbox = False
            if not valid_bbox:
                issues.append(
                    AuditIssue(
                        rule_id="R1_PROVENANCE_BOUNDS",
                        brief_rule=1,
                        severity="ERROR",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"BI_Fact_Feed!M{r}",
                        message=f"Invalid normalized bbox_coords {bbox_str!r}.",
                        actual_value=bbox_str,
                        expected_value="left,top,width,height in [0.0, 1.0]",
                    )
                )


# ---------------------------------------------------------------------------
# Layer 3: Completeness, Cross-Tab Consistency & Source-Document Checks
# ---------------------------------------------------------------------------

CITATION_CELL_RE = re.compile(r"^([A-Z]{1,6})_Audited\.pdf \(p\. (\d+)\)$")
QUARTER_HEADER_RE = re.compile(r"^Q[1-4] \d{4}$")
TABLE_TOKEN_RE = re.compile(r"^\(?-?\$?\s*[\d,]+(?:\.\d+)?\)?\s*%?$")
YOY_ONLY_RE = re.compile(r"(\d+(?:\.\d+)?)%\s+(?:year-over-year|more\b|increase over)", re.IGNORECASE)
DOLLAR_AMOUNT_RE = re.compile(r"\$\s?[\d.,]+\s*(?:billion|million)", re.IGNORECASE)
EX_FX_RES = (
    re.compile(r"(?:increased|decreased|grew)\s+(\d+(?:\.\d+)?)%\s+excluding changes in foreign exchange", re.IGNORECASE),
    re.compile(r"Excluding the \$[\d.]+ billion (?:un)?favorable impact[^•]*?net sales increased (\d+(?:\.\d+)?)%", re.IGNORECASE),
)
CAPITAL_POLICY_RE = re.compile(r"[^.•]*\bintends to\b[^.•]*\b(?:dividend|repurchase|buyback)[^.•]*\.", re.IGNORECASE)
KPI_LABEL_STOPWORDS = frozenset(
    {"kpi", "yoy", "y", "growth", "worldwide", "ww", "of", "the", "and", "in", "q", "change", "total", "percent"}
)


class SourceDocument:
    """Page-indexed text of an issuer source PDF used for citation and completeness checks."""

    def __init__(self, ticker: str, path: Path) -> None:
        import pymupdf

        self.ticker = ticker
        self.path = path
        doc = pymupdf.open(path)
        try:
            raw_pages = [page.get_text("text") for page in doc]
        finally:
            doc.close()
        self.page_lines: list[list[str]] = [[ln.strip() for ln in t.splitlines()] for t in raw_pages]
        self.page_flat: list[str] = [self._flatten(t) for t in raw_pages]
        self._pattern_cache: dict[float, list[re.Pattern[str]]] = {}

    @staticmethod
    def _flatten(text: str) -> str:
        s = text.replace("\u2019", "'").replace("\u2014", " — ")
        s = re.sub(r"-\s*\n\s*", "-", s)
        return re.sub(r"\s+", " ", s)

    def _value_patterns(self, value: float) -> list[re.Pattern[str]]:
        key = round(abs(float(value)), 6)
        if key in self._pattern_cache:
            return self._pattern_cache[key]
        if abs(key - round(key)) < 1e-9:
            txt = f"{int(round(key)):,}"
        else:
            txt = f"{key:,.2f}".rstrip("0").rstrip(".")
        pats = [re.compile(rf"(?<![\d,.]){re.escape(txt)}(?![\d,]|\.\d)")]
        if key >= 1000:
            pats.append(re.compile(rf"(?<![\d.]){re.escape(f'{key / 1000:.1f}')}\s*billion", re.IGNORECASE))
        self._pattern_cache[key] = pats
        return pats

    def page_has_value(self, page: int, value: float) -> bool:
        if page < 1 or page > len(self.page_flat):
            return False
        return any(p.search(self.page_flat[page - 1]) for p in self._value_patterns(value))

    def pages_with_value(self, value: float) -> list[int]:
        return [i + 1 for i in range(len(self.page_flat)) if self.page_has_value(i + 1, value)]

    def find_normalized_bbox(self, page: int, value: float) -> tuple[float, float, float, float] | None:
        """Locate an unambiguous normalized `(left, top, width, height)` bounding box for `value` on 1-indexed `page`."""
        import pymupdf

        if page < 1 or page > len(self.page_flat):
            return None
        key = round(abs(float(value)), 6)
        txt = f"{int(round(key)):,}" if abs(key - round(key)) < 1e-9 else f"{key:,.2f}".rstrip("0").rstrip(".")
        doc = pymupdf.open(self.path)
        try:
            p_obj = doc[page - 1]
            pw, ph = p_obj.rect.width, p_obj.rect.height
            if pw <= 0 or ph <= 0:
                return None
            rects = p_obj.search_for(txt)
            if len(rects) == 1:
                r = rects[0]
                return (
                    max(0.0, r.x0 / pw),
                    max(0.0, r.y0 / ph),
                    min(1.0, (r.x1 - r.x0) / pw),
                    min(1.0, (r.y1 - r.y0) / ph),
                )
            return None
        finally:
            doc.close()


def _discover_source_documents(
    wb: Any,
    workbook_dir: Path | None,
    source_dir: Path | None,
) -> dict[str, SourceDocument]:
    """Map each ticker in the workbook to its source PDF (original filing preferred, audited copy fallback)."""
    tickers: set[str] = set()
    notes_names: dict[str, str] = {}
    for ws in wb.worksheets:
        if ws.title == "BI_Fact_Feed":
            continue
        for r in range(5, ws.max_row + 1):
            t = str(ws.cell(row=r, column=2).value or "").strip().upper()
            if re.fullmatch(r"[A-Z]{1,6}", t):
                tickers.add(t)
                if ws.title == "Notes":
                    lbl = str(ws.cell(row=r, column=3).value or "").lower()
                    fname = str(ws.cell(row=r, column=4).value or "").strip()
                    if "source" in lbl and fname.lower().endswith(".pdf"):
                        notes_names[t] = fname

    search_dirs: list[Path] = []
    for d in (source_dir, workbook_dir, workbook_dir.parent if workbook_dir else None, Path.cwd()):
        if d is not None and d not in search_dirs:
            search_dirs.append(d)

    found: dict[str, SourceDocument] = {}
    for t in sorted(tickers):
        candidates: list[Path] = []
        if t in notes_names:
            candidates += [d / notes_names[t] for d in search_dirs]
        candidates += [d / f"{t}_Audited.pdf" for d in search_dirs]
        for cand in candidates:
            if cand.is_file():
                try:
                    found[t] = SourceDocument(t, cand)
                except Exception:  # noqa: BLE001 - unreadable PDF should not abort the audit
                    continue
                break
    return found


def _ticker_text_corpus(wb: Any, ticker: str) -> tuple[str, list[tuple[str, str, int, int, Any]]]:
    """Return lowercase joined text of all cells for `ticker` and a list of numeric cells."""
    texts: list[str] = []
    nums: list[tuple[str, str, int, int, Any]] = []
    for ws in wb.worksheets:
        if ws.title == "BI_Fact_Feed":
            continue
        for r in range(5, ws.max_row + 1):
            if str(ws.cell(row=r, column=2).value or "").strip().upper() != ticker:
                continue
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, str) and not v.startswith("="):
                    texts.append(v)
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    nums.append((ws.title, str(ws.cell(row=r, column=3).value or ""), r, c, v))
    return re.sub(r"\s+", " ", " ".join(texts)).lower(), nums


def _audit_cash_flow_prior_period_gaps(ws: Worksheet, wb_name: str, issues: list[AuditIssue]) -> None:
    """Flag literal rows missing a prior-period value when the rest of their block has one (Rule 1)."""
    cur_col = column_index_from_string(_find_header_col(ws, "cumulative (fy", default="G"))
    pri_col = column_index_from_string(_find_header_col(ws, "prior cumulative", default="H"))

    blocks: list[list[int]] = []
    current: list[int] = []
    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "").strip()
        if not tkr:
            if current:
                blocks.append(current)
            current = []
            continue
        current.append(r)
    if current:
        blocks.append(current)

    for block in blocks:
        literal_rows = []
        for r in block:
            cur_v = ws.cell(row=r, column=cur_col).value
            unit = str(ws.cell(row=r, column=4).value or "")
            if isinstance(cur_v, (int, float)) and not isinstance(cur_v, bool) and unit != "$B":
                literal_rows.append(r)
        with_prior = [r for r in literal_rows if ws.cell(row=r, column=pri_col).value not in (None, "")]
        if len(with_prior) < 2:
            continue
        for r in literal_rows:
            if ws.cell(row=r, column=pri_col).value in (None, ""):
                label = str(ws.cell(row=r, column=3).value or "")
                issues.append(
                    AuditIssue(
                        rule_id="R1_PRIOR_PERIOD_GAP",
                        brief_rule=1,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"Cash Flow!{get_column_letter(pri_col)}{r}",
                        message=(
                            f"'{label}' has a current value but no prior-period value, while "
                            f"{len(with_prior)} other rows in the same block show both periods."
                        ),
                        actual_value="blank",
                        expected_value="Prior-period comparative (e.g., beginning balance of the period / prior balance date)",
                    )
                )


def _audit_cross_tab_metric_consistency(
    wb: Any,
    evaluators: dict[str, ExcelSheetEvaluator],
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Flag the same metric shown with different values across tabs without a reconciling note (Rule 1)."""
    families = {"share repurchases": ("repurchase",)}
    notes_text = ""
    if "Notes" in wb.sheetnames:
        ws_n = wb["Notes"]
        notes_text = " ".join(
            str(ws_n.cell(row=r, column=c).value or "")
            for r in range(5, ws_n.max_row + 1)
            for c in range(3, 6)
        ).lower()

    sheet_scope_cols = {
        "Financials": {"q": "E", "cum": "I"},
        "Cash Flow": {
            "q": _find_header_col(wb["Cash Flow"], "current quarter", default="E") if "Cash Flow" in wb.sheetnames else "E",
            "cum": _find_header_col(wb["Cash Flow"], "cumulative (fy", default="H") if "Cash Flow" in wb.sheetnames else "H",
        },
    }

    for fam_name, keywords in families.items():
        observed: dict[tuple[str, str], list[tuple[str, float]]] = {}
        for sheet_name, cols in sheet_scope_cols.items():
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            ev = evaluators[sheet_name]
            for r in range(5, ws.max_row + 1):
                tkr = str(ws.cell(row=r, column=2).value or "").strip().upper()
                label = str(ws.cell(row=r, column=3).value or "").lower()
                unit = str(ws.cell(row=r, column=4).value or "")
                if not tkr:
                    continue
                if all(k in label for k in keywords) and unit == "$M":
                    for scope, col in cols.items():
                        v = ev.eval_cell(f"{col}{r}")
                        if isinstance(v, (int, float)) and not isinstance(v, bool):
                            observed.setdefault((tkr, scope), []).append((f"{sheet_name}!{col}{r}", float(v)))
                # Highlight / fact text quoting the metric in billions (e.g., '$70.0 billion' for nine months)
                if sheet_name == "Financials" and label.startswith("highlight"):
                    txt = str(ws.cell(row=r, column=5).value or "")
                    if all(k in txt.lower() for k in keywords):
                        scope = "cum" if re.search(r"nine months|six months|year ended|fiscal year", txt, re.I) else "q"
                        for amt in re.findall(r"\$([\d.]+)\s*billion", txt, re.IGNORECASE):
                            observed.setdefault((tkr, scope), []).append((f"{sheet_name}!E{r} (text)", float(amt) * 1000))

        for (tkr, scope), obs in observed.items():
            vals = [v for _, v in obs]
            if len(obs) < 2 or (max(vals) - min(vals)) <= 1.0:
                continue
            if any(k in notes_text for k in keywords):
                continue
            issues.append(
                AuditIssue(
                    rule_id="R1_CROSS_TAB_METRIC_INCONSISTENCY",
                    brief_rule=1,
                    severity="WARNING",
                    target="workbook",
                    workbook_name=wb_name,
                    location="; ".join(loc for loc, _ in obs),
                    message=(
                        f"{tkr} {fam_name} ({'cumulative' if scope == 'cum' else 'quarter'}) shown with different "
                        f"values across tabs ({', '.join(f'{v:,.0f}' for v in vals)}) and no Notes entry explains the basis."
                    ),
                    actual_value=", ".join(f"{loc}={v:,.0f}" for loc, v in obs),
                    expected_value="Single basis, or label each basis (equity statement / footnote / cash paid) and reconcile on Notes",
                )
            )


def _audit_citation_pages(
    wb: Any,
    sources: dict[str, SourceDocument],
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Verify each row's cited page actually contains that row's extracted literal values (Rule 1)."""
    for sheet_name in ("Financials", "Segments", "Cash Flow", "Guidance"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        for r in range(5, ws.max_row + 1):
            tkr = str(ws.cell(row=r, column=2).value or "").strip().upper()
            src = sources.get(tkr)
            if src is None:
                continue
            cit_page: int | None = None
            cit_col: int | None = None
            for c in range(ws.max_column, 3, -1):
                m = CITATION_CELL_RE.match(str(ws.cell(row=r, column=c).value or "").strip())
                if m:
                    cit_page, cit_col = int(m.group(2)), c
                    break
            if cit_page is None or cit_col is None:
                continue
            misplaced: list[str] = []
            other_pages: set[int] = set()
            for c in range(5, cit_col):
                cell = ws.cell(row=r, column=c)
                v = cell.value
                if not isinstance(v, (int, float)) or isinstance(v, bool):
                    continue
                if "%" in (cell.number_format or "") or abs(v) < 100:
                    continue
                if src.page_has_value(cit_page, v):
                    continue
                pages = src.pages_with_value(v)
                if pages:
                    misplaced.append(f"{get_column_letter(c)}{r}={v:,.0f} (p. {', '.join(map(str, pages[:3]))})")
                    other_pages.update(pages[:3])
            if misplaced:
                label = str(ws.cell(row=r, column=3).value or "")
                issues.append(
                    AuditIssue(
                        rule_id="R1_CITATION_PAGE_MISMATCH",
                        brief_rule=1,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"{sheet_name}!{get_column_letter(cit_col)}{r}",
                        message=(
                            f"'{label}' is cited to p. {cit_page}, but {len(misplaced)} value(s) on the row "
                            f"appear only on other page(s)."
                        ),
                        actual_value=f"Cited p. {cit_page}; " + "; ".join(misplaced),
                        expected_value=f"Cite p. {', '.join(map(str, sorted(other_pages)))} for those cells (or per-cell citations)",
                    )
                )


def _audit_kpi_prior_period_source_gaps(
    wb: Any,
    sources: dict[str, SourceDocument],
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Flag KPI rows whose prior-year column is blank although the cited multi-quarter table discloses it."""
    if "Financials" not in wb.sheetnames:
        return
    ws = wb["Financials"]
    cur_lbl = pri_lbl = ""
    for r in range(5, ws.max_row + 1):
        tkr = str(ws.cell(row=r, column=2).value or "").strip().upper()
        e_v, f_v = ws.cell(row=r, column=5).value, ws.cell(row=r, column=6).value
        if not tkr:
            if isinstance(e_v, str) and isinstance(f_v, str):
                cur_lbl = re.sub(r"^fiscal\s+", "", e_v.strip(), flags=re.IGNORECASE)
                pri_lbl = re.sub(r"^fiscal\s+", "", f_v.strip(), flags=re.IGNORECASE)
            continue
        label = str(ws.cell(row=r, column=3).value or "")
        if not label.lower().startswith("kpi:") or f_v not in (None, ""):
            continue
        h_v = ws.cell(row=r, column=8).value
        if not isinstance(e_v, (int, float)) and not isinstance(h_v, (int, float)):
            continue
        src = sources.get(tkr)
        m = CITATION_CELL_RE.match(str(ws.cell(row=r, column=13).value or "").strip())
        if src is None or m is None:
            continue
        page = int(m.group(2))
        if page < 1 or page > len(src.page_lines):
            continue
        lines = src.page_lines[page - 1]
        headers = []
        for ln in lines:
            if QUARTER_HEADER_RE.match(ln) and ln not in headers:
                headers.append(ln)
        if cur_lbl not in headers or pri_lbl not in headers:
            continue
        keywords = [w for w in re.findall(r"[a-z]+", label.lower()) if w not in KPI_LABEL_STOPWORDS]
        needs_growth = bool(re.search(r"yoy|y/y|growth", label, re.IGNORECASE))
        match_idx = None
        for i, ln in enumerate(lines):
            low = ln.lower()
            if keywords and all(k in low for k in keywords) and (
                not needs_growth or any(g in low for g in ("y/y", "yoy", "growth"))
            ):
                match_idx = i
                break
        if match_idx is None:
            continue
        tokens: list[str] = []
        for ln in lines[match_idx + 1 :]:
            if ln in ("", "$"):
                continue
            if TABLE_TOKEN_RE.match(ln) or ln.upper() == "N/A":
                tokens.append(ln)
                if len(tokens) >= len(headers):
                    break
            else:
                break
        if len(tokens) < len(headers):
            continue
        prior_tok = tokens[headers.index(pri_lbl)]
        if prior_tok.upper() == "N/A":
            continue
        issues.append(
            AuditIssue(
                rule_id="R1_PRIOR_PERIOD_GAP",
                brief_rule=1,
                severity="WARNING",
                target="workbook",
                workbook_name=wb_name,
                location=f"Financials!F{r}",
                message=(
                    f"'{label}' shows only {cur_lbl}; the cited p. {page} table also discloses {pri_lbl} "
                    f"({prior_tok.strip()})."
                ),
                actual_value="blank",
                expected_value=f"{pri_lbl} = {prior_tok.strip()}",
            )
        )


def _audit_source_disclosure_coverage(
    wb: Any,
    sources: dict[str, SourceDocument],
    wb_name: str,
    issues: list[AuditIssue],
) -> None:
    """Find quantified source disclosures that never reached the workbook (Rules 2 & 4)."""
    seg_ws = wb["Segments"] if "Segments" in wb.sheetnames else None
    fin_ws = wb["Financials"] if "Financials" in wb.sheetnames else None

    for tkr, src in sources.items():
        corpus, nums = _ticker_text_corpus(wb, tkr)
        seen: set[tuple[str, str]] = set()

        # Segment names for this ticker (rows with a literal current-quarter value on Segments)
        seg_names: list[str] = []
        if seg_ws is not None:
            for r in range(5, seg_ws.max_row + 1):
                if str(seg_ws.cell(row=r, column=2).value or "").strip().upper() != tkr:
                    continue
                if isinstance(seg_ws.cell(row=r, column=5).value, (int, float)):
                    name = str(seg_ws.cell(row=r, column=3).value or "").strip()
                    if name and name not in seg_names:
                        seg_names.append(name)
        seg_exfx_cols = (
            [c for c in range(1, seg_ws.max_column + 1) if "ex-fx" in str(seg_ws.cell(row=4, column=c).value or "").lower()]
            if seg_ws is not None
            else []
        )

        for page_no, flat in enumerate(src.page_flat, start=1):
            for bullet in re.split(r"•", flat):
                bullet = bullet.strip()
                if not bullet:
                    continue
                snippet = bullet[:180]

                # (a) YoY-only % disclosures (no absolute $ amount in the clause) missing from workbook
                if not DOLLAR_AMOUNT_RE.search(bullet):
                    for m in YOY_ONLY_RE.finditer(bullet):
                        pct = m.group(1)
                        key = ("yoy", f"{pct}|{snippet[:60]}")
                        if key in seen or f"{pct}%" in corpus:
                            continue
                        seen.add(key)
                        issues.append(
                            AuditIssue(
                                rule_id="R2_YOY_ONLY_DROPPED",
                                brief_rule=2,
                                severity="WARNING",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"{tkr} source p. {page_no}",
                                message=f"Source discloses a YoY-only change ({pct}%) that does not appear anywhere in the workbook.",
                                actual_value="absent",
                                expected_value=f"Include {pct}% (actual value only if derivable): \"{snippet}\"",
                            )
                        )

                # (b) Disclosed ex-FX growth rates missing from ex-FX cells
                for rx in EX_FX_RES:
                    for m in rx.finditer(bullet):
                        pct_val = float(m.group(1)) / 100.0
                        target_seg = next(
                            (n for n in sorted(seg_names, key=len, reverse=True) if re.search(rf"\b{re.escape(n)}\b", bullet[: m.start()])),
                            None,
                        )
                        present = False
                        if target_seg and seg_ws is not None:
                            for r in range(5, seg_ws.max_row + 1):
                                if (
                                    str(seg_ws.cell(row=r, column=2).value or "").strip().upper() == tkr
                                    and str(seg_ws.cell(row=r, column=3).value or "").strip() == target_seg
                                ):
                                    for c in seg_exfx_cols:
                                        v = seg_ws.cell(row=r, column=c).value
                                        if isinstance(v, (int, float)) and abs(float(v) - pct_val) < 1e-6:
                                            present = True
                        elif fin_ws is not None:
                            for sheet, lbl, _r, _c, v in nums:
                                if sheet == "Financials" and "ex-fx" in lbl.lower() and abs(float(v) - pct_val) < 1e-6:
                                    present = True
                        key = ("exfx", f"{target_seg}|{m.group(1)}")
                        if present or key in seen:
                            continue
                        seen.add(key)
                        issues.append(
                            AuditIssue(
                                rule_id="R2_EX_FX_DISCLOSED_MISSING",
                                brief_rule=2,
                                severity="WARNING",
                                target="workbook",
                                workbook_name=wb_name,
                                location=f"{tkr} source p. {page_no} -> {'Segments' if target_seg else 'Financials'}",
                                message=(
                                    f"Source discloses {m.group(1)}% growth excluding FX for "
                                    f"{target_seg or 'consolidated net sales'}, but no ex-FX cell carries it."
                                ),
                                actual_value="absent",
                                expected_value=f"Ex-FX cell = {m.group(1)}% (\"{snippet}\")",
                            )
                        )

            # (c) Stated forward capital-return policy sentences omitted
            for m in CAPITAL_POLICY_RE.finditer(flat):
                sentence = m.group(0).strip()
                probe = re.search(r"intends to\s+(\w+\s+\w+\s+\w+)", sentence, re.IGNORECASE)
                probe_txt = f"intends to {probe.group(1)}".lower() if probe else sentence.lower()[:40]
                key = ("policy", probe_txt)
                if probe_txt in corpus or key in seen:
                    continue
                seen.add(key)
                issues.append(
                    AuditIssue(
                        rule_id="R4_DISCLOSED_DATA_OMITTED",
                        brief_rule=4,
                        severity="WARNING",
                        target="workbook",
                        workbook_name=wb_name,
                        location=f"{tkr} source p. {page_no}",
                        message="Source states a forward capital-return policy that is not in the workbook.",
                        actual_value="absent",
                        expected_value=sentence[:180],
                    )
                )


# ---------------------------------------------------------------------------
# CLI Entrypoint (`uv run python -m src.audit_framework`)
# ---------------------------------------------------------------------------


def _render_cli_table(reports: list[WorkbookAuditReport]) -> None:
    tbl = Table(title="LP Earnings Output Validation & Remediation Audit")
    tbl.add_column("Workbook", style="bold")
    tbl.add_column("Rule ID", style="cyan")
    tbl.add_column("Brief Rule", justify="center")
    tbl.add_column("Severity")
    tbl.add_column("Location")
    tbl.add_column("Status")
    tbl.add_column("Finding")

    total_open_errors = 0
    total_open_warnings = 0
    total_fixed = 0

    for rep in reports:
        wb_short = Path(rep.workbook_path).name
        if not rep.issues:
            tbl.add_row(wb_short, "ALL_RULES", "1–4", "[green]PASS[/green]", "All 5 Sheets", "[green]CLEAN[/green]", "0 issues detected")
            continue
        for iss in rep.issues:
            sev_str = f"[red]{iss.severity}[/red]" if iss.severity == "ERROR" else f"[yellow]{iss.severity}[/yellow]"
            if iss.auto_fixed:
                status_str = "[bold green]FIXED[/bold green]"
                total_fixed += 1
            else:
                status_str = "[bold red]OPEN[/bold red]" if iss.severity == "ERROR" else "[yellow]OPEN[/yellow]"
                if iss.severity == "ERROR":
                    total_open_errors += 1
                else:
                    total_open_warnings += 1
            tbl.add_row(
                wb_short,
                iss.rule_id,
                f"Rule {iss.brief_rule}",
                sev_str,
                iss.location,
                status_str,
                iss.message,
            )

    console.print(tbl)
    console.print(
        f"[bold]Audit Totals:[/bold] Open Errors=[red]{total_open_errors}[/red] | "
        f"Open Warnings=[yellow]{total_open_warnings}[/yellow] | "
        f"Auto-Fixed=[green]{total_fixed}[/green]"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Audit and optionally auto-fix generated LP earnings Excel workbooks.")
    parser.add_argument(
        "paths",
        nargs="*",
        help="Workbook `.xlsx` paths to audit (defaults to `out/*.xlsx`, excluding temporary `~$` lockfiles).",
    )
    parser.add_argument(
        "--fix",
        action="store_true",
        help="Repair auto-fixable formula, sign, period-scope, placeholder, and editorial text defects in-place.",
    )
    parser.add_argument(
        "--report-json",
        type=Path,
        default=Path("out/workbook_audit_report.json"),
        help="Path to write machine-readable audit report JSON.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 1 if any unfixed WARNING or ERROR remains (default fails on open ERRORs).",
    )
    parser.add_argument(
        "--source-dir",
        type=Path,
        default=None,
        help="Directory containing the issuer source PDFs (defaults to workbook folder and CWD).",
    )
    parser.add_argument(
        "--no-source",
        action="store_true",
        help="Skip source-PDF checks (citation pages, disclosed-but-omitted data).",
    )
    args = parser.parse_args()

    if args.paths:
        xlsx_files = [Path(p) for p in args.paths if not Path(p).name.startswith("~$")]
    else:
        xlsx_files = sorted(
            p for p in Path("out").glob("*.xlsx") if not p.name.startswith("~$")
        )

    reports = [
        audit_workbook(p, fix=args.fix, source_dir=args.source_dir, check_source=not args.no_source)
        for p in xlsx_files
    ]
    _render_cli_table(reports)

    if args.report_json:
        args.report_json.parent.mkdir(parents=True, exist_ok=True)
        args.report_json.write_text(
            json.dumps([r.model_dump(mode="json") for r in reports], indent=2),
            encoding="utf-8",
        )

    open_errors = sum(r.error_count for r in reports)
    open_warnings = sum(r.warning_count for r in reports)
    if open_errors > 0 or (args.strict and open_warnings > 0):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
