# Earnings Workbook & Bundle Audit Rule Catalog

Complete reference of deterministic accounting reconciliations (`src/validate.py`) and compliance, bounds, logic, and source-PDF checks (`src/audit_framework.py`) executed by `earnings-workbook-auditor`.

---

## 1. Four-State `Decimal` Accounting Reconciliations (`src/validate.py`)

| Check Category | Identity / Tie-Out Verified | Tolerance | States Emitted |
| :--- | :--- | :--- | :--- |
| **Revenue Decomposition** | `Products Net Sales + Services Net Sales == Total Net Sales` (3M & Cum) | `+/- $1M` | `PASS` / `FAIL` |
| **Gross Margin Identity** | `Total Net Sales - Total Cost of Sales == Gross Margin ($M)` | `+/- $1M` | `PASS` / `DERIVED` / `FAIL` |
| **OpEx Subtotal** | `SUM(opex_breakdown) == Total Operating Expenses` | `+/- $1M` | `PASS` / `FAIL` |
| **Operating Income Identity** | `Net Sales - Total OpEx` (inclusive COS) or `Gross Margin - Total OpEx` `== Operating Income` | `+/- $1M` | `PASS` / `FAIL` |
| **P&L Waterfall to Net Income** | `Operating Income + Non-Op == Pre-Tax`; `Pre-Tax -/+ Tax + Equity-Method == Net Income` | `+/- $1M` | `PASS` / `FAIL` |
| **EPS & Share Dilution** | `Net Income / Basic Shares == Basic EPS`; `Basic + Dilutive Equivalents == Diluted Shares` | `+/- $0.02/sh`, `+/- 1` | `PASS` / `FAIL` |
| **3-Way Revenue Cross-Table** | `Consolidated Net Sales == SUM(Reportable Segments) == SUM(Disaggregated Categories)` | `+/- $1M` | `PASS` / `FAIL` |
| **Segment OpInc Bridge** | `SUM(Reportable Segment OpInc) + SUM(Corporate Reconciling Items) == Consolidated OpInc` | `+/- $1M` | `PASS` / `EXPLAINED_VARIANCE` / `FAIL` |
| **Balance Sheet Identity** | `Total Assets == Total Liabilities + Total Shareholders' Equity` (current & prior BS) | `+/- $1M` | `PASS` / `FAIL` |
| **ASC 230 Restricted Cash** | `CFS Ending Cash & Restricted Cash - BS Unrestricted Cash == Implied Restricted Cash` | `+/- $1M` | `PASS` / `EXPLAINED_VARIANCE` |
| **Net CapEx & FCF Variants** | `Gross CapEx - PPE Proceeds == Net CapEx`; `OCF - Net CapEx == Disclosed FCF` (current & prior) | `+/- $1.5M` | `PASS` / `DERIVED` / `FAIL` |
| **Headline `$B` vs. Table `$M`** | `Headline ($B) * 1000` vs. Statement `$M` | `+/- $55M` (`$0.05B`) | `EXPLAINED_VARIANCE` / `FAIL` |

---

## 2. Bounds, Logic, Structural & Source-PDF Rules (`src/audit_framework.py`)

### Rule 1 — Clarity, Bounds, Formula Logic & Period Consistency

| Rule ID | Layer | Severity | Auto-Fix | Check Specification |
| :--- | :--- | :--- | :--- | :--- |
| `R1_FORMULA_ERROR` | Workbook | `ERROR` | No | Evaluates every `=...` formula via `ExcelSheetEvaluator` (`IF`, `OR`, `AND`, `ISBLANK`, `ISNUMBER`, `IFERROR`, `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX`, `ABS`, `ROUND`); flags any `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?` result. |
| `R1_BOUNDS_VIOLATION` | Bundle & Workbook | `ERROR` | Midpoint (`--fix`) | Enforces domain bounds: `Gross Margin %` in `[-100%, +100%]`, `Operating Margin %` in `[-200%, +100%]`, `Effective Tax Rate %` in `[-100%, +100%]`, `SBC % of Net Sales` in `[0%, +50%]`, `Sales Mix %` per segment in `[0%, 100%]` and subtotal `SUM` in `[99.5%, 100.5%]`, `Shares > 0`, `Employees > 0`, `Gross CapEx >= 0`, `Diluted Shares >= Basic Shares` & `Diluted EPS <= Basic EPS + $0.01` when `Net Income > 0`, and Guidance `Low <= High` with `Midpoint == AVERAGE(Low, High)`. |
| `R1_PROVENANCE_BOUNDS` | Bundle | `ERROR` | No | Verifies `1 <= page <= provenance.num_pages`, normalized `bbox` `(left, top, width, height)` in `[0.0, 1.0]` with positive dimensions and `right/bottom <= 1.05`, and `0.0 <= numerical_confidence <= 1.0`. |
| `R1_SIGN_FLIP_LOGIC` | Workbook | `ERROR` | Yes (`--fix`) | When `Prior * Current < 0` on non-expense rows, YoY `%` must evaluate to `"Loss-to-Profit"` (`Prior < 0 < Cur`) or `"Profit-to-Loss"` (`Prior > 0 > Cur`), never a numeric percentage. |
| `R1_EMPTY_SUM_ZERO_TRAP` | Workbook | `ERROR` | Yes (`--fix`) | Flags bare `=SUM(A5:A9)` formulas that evaluate to `0` across an all-blank range (fabricating `$0M` for an omitted period); repairs to `=IF(COUNT(A5:A9)=0,"",SUM(A5:A9))`. |
| `R1_EXPENSE_SIGN_INVERSION` | Bundle & Workbook | `ERROR` / `WARNING` | Yes (`--fix`) | Normalizes negative-signed tax provisions in bundles and rewrites negative-signed expense/deduction YoY `%` formulas to `(ABS(Cur)-ABS(Prior))/ABS(Prior)`; warns on cross-issuer opposite tax signs. |
| `R1_FCF_PRIOR_MISMATCH` | Bundle & Workbook | `ERROR` | Yes (`--fix`) | Verifies current & prior Derived FCF tie to Disclosed TTM FCF within `$1.5M`, recovers missing prior PPE proceeds algebraically when disclosed FCF is present, and populates blank 3M prior Net CapEx / Derived FCF formulas. |
| `R1_PNL_WATERFALL_GAP` | Workbook | `ERROR` | No | Verifies `Pre-Tax +/- Tax + Equity-Method == Net Income` within `$1.5M` on rendered `Financials` columns `E` and `I` (catches dropped waterfall lines). |
| `R1_CROSS_SHEET_TIEOUT` | Workbook | `ERROR` | No | Reconciles rendered `Segments` Net Sales and Operating Income totals (3M & Cum) to rendered `Financials` totals within `$1.5M`. |
| `R1_RESTRICTED_CASH_BRIDGE` | Workbook | `ERROR` | No | Verifies `Implied Restricted Cash == CFS Ending Cash - BS Cash & Equivalents` within `$1.0M`. |
| `R1_PERIOD_SCOPE_MISMATCH` | Bundle & Workbook | `ERROR` | Yes (`--fix`) | Blocks 12M `TTM` metrics in `3M` quarter cells without explicit `TTM_12M` scope and clears misleading `YoY (%)` formulas on Form 10-Q `9M vs. FY-End` balance-sheet rows. |
| `R1_COLOR_DISCIPLINE` | Workbook | `WARNING` | Yes (`--fix`) | Enforces Wall Street font-color discipline: `#0000FF` (blue) on extracted numeric literals and `#000000` (black) on derived Excel formulas. |
| `R1_DUPLICATE_LINE_ITEM` | Bundle & Workbook | `WARNING` | Bundle (`--fix`) | Flags duplicate P&L lines (e.g., `Cost of Sales` rendered both above Gross Profit and inside `OpEx:`). |
| `R1_ASYMMETRIC_TAB_PERIODS` | Workbook | `WARNING` | No | Flags `Segments` omitting cumulative (FY / 9M) columns or `Cash Flow` omitting `3M YoY (%)` when 3M cash flows exist. |
| `R1_UNIT_INCONSISTENCY` | Workbook | `WARNING` | No | Flags mixed share-count units (`thousands` vs. `millions`) across rows/issuers or rounded single-period `$B` KPIs inside `$M` sheets. |
| `R1_PRIOR_PERIOD_GAP` | Workbook + PDF | `WARNING` | No | Flags rows missing a prior-period comparative when sibling block rows or the cited source PDF table disclose the prior-period figure. |
| `R1_CROSS_TAB_METRIC_INCONSISTENCY` | Workbook | `WARNING` | No | Flags the same economic metric (e.g., 9M share repurchases) appearing across tabs/highlights with differing numbers and no reconciling explanation on `Notes`. |
| `R1_CITATION_PAGE_MISMATCH` | Workbook + PDF | `WARNING` | No | Verifies every cited numeric literal `>= 100` appears on the cited PDF page; suggests candidate pages where the exact value appears. |

### Rule 2 — YoY-Change-Only & Constant-Currency (Ex-FX) Disclosures

| Rule ID | Layer | Severity | Auto-Fix | Check Specification |
| :--- | :--- | :--- | :--- | :--- |
| `R2_YOY_ONLY_MISPLACED` | Bundle & Workbook | `ERROR` | Yes (`--fix`) | Moves YoY-only `%` KPIs out of level columns (`Current Quarter`) into `YoY Change (%)` and clears invalid YoY-of-YoY formulas. |
| `R2_EX_FX_INCOMPLETE` | Workbook | `WARNING` | No | Flags constant-currency rows that show quarterly `%` only while omitting cumulative Ex-FX `%` or derivable constant-currency dollar values. |
| `R2_GUIDANCE_BENCHMARK_MISSING` | Workbook | `WARNING` | No | Flags prose strings placed in `Prior Benchmark` on quantitative guidance rows where a numeric prior-year benchmark is required to derive YoY `$` change bounds. |
| `R2_YOY_ONLY_DROPPED` | Workbook + PDF | `WARNING` | No | Scans source PDF bullets for quantified YoY-only `%` changes absent from the workbook. |
| `R2_EX_FX_DISCLOSED_MISSING` | Workbook + PDF | `WARNING` | No | Scans source PDF bullets for disclosed constant-currency (Ex-FX) growth rates missing from `Financials` or `Segments` Ex-FX cells. |

### Rule 3 — Fact-Only Reporting (Zero Narrative, Puffery, or Telemetry)

| Rule ID | Layer | Severity | Auto-Fix | Check Specification |
| :--- | :--- | :--- | :--- | :--- |
| `R3_PROMOTIONAL_SUPERLATIVE` | Bundle & Workbook | `ERROR` | Yes (`--fix`) | Strips or neutrally rewrites PR puffery (`fastest speeds ever`, `record-breaking`, `biggest ... in over a decade`, `world's largest`). |
| `R3_SAFE_HARBOR_BOILERPLATE` | Bundle & Workbook | `ERROR` | Yes (`--fix`) | Removes SEC forward-looking disclaimers, generic macro/litigation risk lists, seasonality boilerplate, and subjective management `believes` prose. |
| `R3_EDITORIAL_TELEMETRY` | Workbook | `WARNING` | Yes (`--fix`) | Removes vendor branding (`Reducto`), pipeline slogans (`Zero-Hallucination`), job IDs, and credit telemetry from LP-facing cells and cell comment authors. |
| `R3_MARKETING_CLAIM` | Workbook | `WARNING` | No | Advisory check for softer marketing adjectives (`ultra-low`, `X% better price-performance`, `industry-leading`). |
| `R3_PIPELINE_METADATA` | Workbook | `WARNING` | No | Advisory check for internal parser metadata (`SHA-256`, `Column Order:`, `jobid://`) on the `Notes` tab. |
| `R3_GUIDANCE_SCOPE` | Workbook | `WARNING` | No | Flags non-outlook items (e.g., future `ASU` accounting-standard adoption dates) placed on `Guidance` instead of `Notes`. |

### Rule 4 — Missing vs. Disclosed Source Data Hygiene

| Rule ID | Layer | Severity | Auto-Fix | Check Specification |
| :--- | :--- | :--- | :--- | :--- |
| `R4_DIRTY_OMISSION_PLACEHOLDER` | Workbook | `WARNING` | Yes (`--fix`) | Unmerges and clears prose placeholder rows spanning numeric bound columns when quantitative guidance is omitted in a Form 10-Q. |
| `R4_DISCLOSED_DATA_OMITTED` | Workbook + PDF | `WARNING` | No | Scans source PDFs for stated forward capital-return / dividend / repurchase policy commitments omitted from the workbook. |
