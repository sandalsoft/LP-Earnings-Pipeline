---
name: earnings-workbook-auditor
description: >-
  Run deterministic accounting reconciliations, domain bounds checks, Excel
  formula and sign-flip logic verification, period-scope consistency checks, PDF
  citation-page audits, and fact-only reporting compliance checks (with optional
  auto-remediation) on extracted financial JSON bundles and generated .xlsx
  earnings workbooks. Use when auditing, validating, QA-checking, or repairing
  10-Q, 10-K, earnings-release, or LP portfolio Excel workbooks and extraction
  bundles against source PDFs.
---

# earnings-workbook-auditor

Perform end-to-end validation, bounds checking, formula/logic verification, and source-PDF cross-checking on financial extraction bundles (`DocumentExtractionBundle` JSON) and rendered LP earnings workbooks (`.xlsx`).

## Quick Start

Run the packaged unified CLI helper [run_audit.py](./scripts/run_audit.py), which orchestrates four-state `Decimal` accounting tie-outs (`src.validate`), bundle-level bounds/provenance checks, and workbook-level formula/bounds/logic/PDF checks (`src.audit_framework`):

```bash
# 1. Full read-only audit (offline fixture or cached bundles + out/*.xlsx + source PDFs)
uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py --offline-fixtures

# 2. Strict CI gate (exits 1 on any open FAIL, ERROR, or WARNING)
uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py --offline-fixtures --strict

# 3. Audit specific workbook(s) and bundle(s) against a custom PDF folder
uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py \
  --xlsx out/AMZN_Q4_2024.xlsx out/AAPL_FQ3_2024.xlsx \
  --bundles .cache/bundles/amzn.json .cache/bundles/aapl.json \
  --source-dir .

# 4. Auto-remediate deterministic formula, sign, period-scope, midpoint, and boilerplate defects
uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py --fix
```

For the full rule-by-rule specification, thresholds, and remediation actions, read [rule_catalog.md](./references/rule_catalog.md).

## Four-Stage Audit Workflow

### Stage 1: Four-State `Decimal` Accounting Reconciliation
Verify every within-table and cross-table accounting identity using exact `Decimal` math (never `float`) and classify outcomes into four states so legitimate GAAP differences are documented rather than silently overwritten:
- **`PASS`**: Exact tie-out within `+/- $1M` table rounding tolerance (revenue components, OpEx subtotals, `Gross Margin == Net Sales - Cost of Sales`, P&L waterfall `Pre-Tax -/+ Tax + Equity-Method == Net Income`, `Assets == Liabilities + Equity`, segment revenue sum `== Consolidated Net Sales`).
- **`DERIVED`**: Metric computed via auditable Excel formula from verified inputs (`Net CapEx`, `Derived FCF`, `Operating Margin %`, `Sales Mix %`).
- **`EXPLAINED_VARIANCE`**: Reconciled GAAP basis difference documented on `Notes` (e.g., ASC 230 restricted cash bridging Cash Flow ending cash to Balance Sheet cash; unallocated corporate R&D/G&A bridging segment operating income to consolidated operating income; rounded `$B` headline prose within `+/- $55M` of `$M` statement tables).
- **`FAIL`**: True arithmetic break (column shift, sign inversion, dropped waterfall line, or OCR error).

### Stage 2: Domain & Provenance Bounds Checking
Check numerical plausibility and citation coordinate bounds across both JSON bundles and rendered sheets:
- **Percentage & `100x` Scaling Bounds (`R1_BOUNDS_VIOLATION`)**: Catch unscaled literals (e.g., `46.3` written into a `0.0%` cell instead of `0.463`):
  - `Gross Margin (%)` in `[-100%, +100%]` (`[-1.0, 1.0]`)
  - `Operating Margin (%)` in `[-200%, +100%]` (`[-2.0, 1.0]`)
  - `Effective Tax Rate (%)` in `[-100%, +100%]` (`[-1.0, 1.0]`)
  - `Stock-Based Compensation (% of Net Sales)` in `[0%, +50%]` (`[0.0, 0.5]`)
  - Segment/category `Sales Mix (%)` in `[0%, 100%]`, with every subtotal summing to `100.0% +/- 0.5%` (`[0.995, 1.005]`).
- **Share Dilution, EPS & Physical Magnitude Bounds (`R1_BOUNDS_VIOLATION`)**:
  - `Basic Shares > 0`, `Diluted Shares > 0`, `Employees > 0`, and `Gross CapEx >= 0` (magnitude convention so `FCF = OCF - Net CapEx` never double-inverts).
  - When `Net Income > 0`: require `Diluted Shares >= Basic Shares` and `Diluted EPS <= Basic EPS + $0.01`.
- **Forward Guidance Range Bounds (`R1_BOUNDS_VIOLATION`)**: Require `Low Bound <= High Bound` and `Midpoint == AVERAGE(Low, High)` within `1e-4`.
- **Citation Provenance Bounds (`R1_PROVENANCE_BOUNDS`)**: Require `1 <= page <= num_pages`, normalized `bbox` `(left, top, width, height)` within `[0.0, 1.0]` (`width > 0`, `height > 0`, `left + width <= 1.05`, `top + height <= 1.05`), and `0.0 <= numerical_confidence <= 1.0`.

### Stage 3: Excel Formula, Sign & Period-Scope Logic Checking
Load workbooks with `data_only=False` and evaluate live formulas via `ExcelSheetEvaluator`:
- **Formula Errors & Color Discipline (`R1_FORMULA_ERROR`, `R1_COLOR_DISCIPLINE`)**: Zero `#REF!`, `#DIV/0!`, `#VALUE!`, or `#NAME?` evaluations; blue font (`#0000FF`) on extracted literals and black font (`#000000`) on derived formulas.
- **Zero-Crossing Sign-Flip Logic (`R1_SIGN_FLIP_LOGIC`)**: When `Prior * Current < 0` on an income/cash-flow row (e.g., `-419` loss to `+1,315` profit), YoY `%` must evaluate to `"Loss-to-Profit"` or `"Profit-to-Loss"`, never a misleading numeric percentage.
- **Negative-Expense YoY `%` Direction (`R1_EXPENSE_SIGN_INVERSION`)**: Negative-signed expense or corporate deduction rows must measure magnitude growth `(ABS(Cur) - ABS(Prior)) / ABS(Prior)` so rising expenses show positive `+YoY %`.
- **Empty-Range `=SUM(...)` Zero-Trap (`R1_EMPTY_SUM_ZERO_TRAP`)**: Bare `=SUM(A5:A9)` across all-blank cells fabricates a `$0M` reported subtotal for an omitted period; wrap with `=IF(COUNT(A5:A9)=0,"",SUM(A5:A9))`.
- **Period-Scope & Unit Consistency (`R1_PERIOD_SCOPE_MISMATCH`, `R1_ASYMMETRIC_TAB_PERIODS`, `R1_UNIT_INCONSISTENCY`, `R2_YOY_ONLY_MISPLACED`)**: Never place 12M `TTM` figures in `3M` quarter cells, never label a Form 10-Q `9M vs. FY-End` balance-sheet change as `YoY (%)`, never mix `thousands` and `millions` share counts in the same column without normalization, and place YoY-only `%` metrics in the `YoY Change (%)` column rather than level columns.

### Stage 4: Source-PDF Verification, Completeness & Fact-Only Hygiene
When source PDFs are available, index every PDF page via `pymupdf` (`SourceDocument`) and verify:
- **Citation Page Accuracy (`R1_CITATION_PAGE_MISMATCH`)**: Every cited literal `>= 100` must appear on the exact cited PDF page (flagging off-by-one or wrong-note page citations with candidate actual pages).
- **Cross-Tab Basis Consistency (`R1_CROSS_TAB_METRIC_INCONSISTENCY`)**: Flag identical metrics reported on multiple tabs/highlights under different accounting bases (e.g., cash-settled vs. trade-date share repurchases) without an explicit reconciling note on `Notes`.
- **Missing vs. Disclosed Data Hygiene (`R1_PRIOR_PERIOD_GAP`, `R2_YOY_ONLY_DROPPED`, `R2_EX_FX_DISCLOSED_MISSING`, `R4_DISCLOSED_DATA_OMITTED`, `R4_DIRTY_OMISSION_PLACEHOLDER`)**: Cleanly omit metrics absent from the source (e.g., 3M cash flows in a 9M-only Form 10-Q) without merged text placeholders across numeric cells, while flagging disclosed prior-period values, Ex-FX growth rates, YoY-only figures, or dividend/buyback policies dropped from the workbook.
- **Fact-Only Reporting (`R3_*`)**: Strip promotional superlatives (`fastest ever`, `world's largest`), SEC safe-harbor/seasonality boilerplate, and internal pipeline telemetry (`SHA-256`, `job_id`, credit counts).

## Verification Checklist

### Two-Gate Pre-Write Pipeline Architecture (`src/pipeline.py`)
When running `uv run python -m src.pipeline` (with `--offline-fixtures` or live Reducto extraction), deliverables in `out/` are protected by two pre-write gates:
1. **Gate 1 — Pre-Render Bundle + PDF Gate (`audit_and_fix_bundle(..., pdf_path=...)` + `validate_bundle` + `enforce_bundle_gate`)**: Validates and repairs the `DocumentExtractionBundle` (including unambiguous PDF citation-page & `bbox` re-anchoring and ratio/EPS bounds) *before* `{TICKER}_Audited.pdf` or any workbook is built. On accounting `FAIL` or unfixed `ERROR`, quarantines `{TICKER}_failed_bundle.json` to `out/quarantine/` and aborts before rendering.
2. **Gate 2 — Pre-Publish In-Memory Workbook Gate (`build_*_workbook` + `publish_validated_workbook`)**: Audits and auto-heals the `openpyxl.Workbook` in memory *before* writing to `out/*.xlsx`, atomically promoting via `.replace()` when `error_count == 0` or diverting failed drafts to `out/quarantine/<workbook>.xlsx`.

### Post-Change Verification Steps
After applying fixes or updating `schemas/`, `src/excel_writer.py`, or `src/validate.py`:
1. Re-run `uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py --offline-fixtures` and confirm `Open Errors = 0` and `Accounting FAIL = 0` (inspect `out/unified_audit_report.json` for any remaining advisory `WARNING` items).
2. Run the offline regression suite to ensure all checks, gates, and repairs remain green:
   ```bash
   REDUCTO_API_KEY="" uv run pytest -q
   ```
