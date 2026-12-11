# IMPLEMENTATION_PLAN.md — Reducto LP Quarterly Earnings Automation Pipeline

## 0. Objective & Non-Negotiable Rules

Build a production-grade, issuer-agnostic Python pipeline using **Reducto V3 SDK (`reducto`)** that ingests heterogeneous quarterly financial PDFs, classifies the issuer and filing type, parses once with `r-1`, extracts structured financial data with bounding-box citations via `jobid://`, runs deterministic `Decimal` accounting reconciliations, generates annotated audit PDFs, and writes institutional-grade Excel workbooks.

### Critical Domain & Safety Constraints
1. **Two Distinct Issuers — NEVER Blend Figures:**
   - `/workspace/next-role/opps/reducto/AMZN-Q4-2024-Earnings-Release.pdf` -> **Amazon.com, Inc. (`AMZN`)**, Q4 & Full-Year 2024 Earnings Release (ended Dec 31, 2024; 13 pages). Columns run **oldest-to-newest (`2023 -> 2024`)**.
   - `/workspace/next-role/opps/reducto/_10-Q-Q3-2024-As-Filed.pdf` (or `AAPL-10-Q-Q3-2024-As-Filed.pdf` — check both paths) -> **Apple Inc. (`AAPL`)**, Form 10-Q for Fiscal Q3 2024 (ended June 29, 2024; 28 pages). Columns run **newest-to-oldest (`2024 -> 2023`)**. Cash flows are **Nine Months Ended** only.
2. **Zero Hallucination / Omit Undisclosed Data:**
   - Do NOT invent quarterly Operating Cash Flow, quarterly CapEx, quarterly Free Cash Flow, lease liabilities, quantitative forward guidance, unit volumes, or headcount for Apple. Leave missing cells blank/omitted and log the omission reason on the `Notes` sheet.
   - Do NOT silently overwrite GAAP accounting variances (e.g., Cash Flow ending cash including restricted cash vs. Balance Sheet unrestricted cash, or Apple's segment operating income vs. consolidated operating income). Reconcile and label them explicitly.
3. **Wall Street Workbook Standards:**
   - Exact five required sheet names in every workbook: `Financials`, `Segments`, `Cash Flow`, `Guidance`, `Notes`. Place `Key Business Metrics` in a clearly titled bottom block on `Financials`.
   - **Blue font (`#0000FF`)** for Reducto-extracted literal values; **Black font (`#000000`) with live Excel formulas (`=D6/D5`, `=SUM(...)`)** for all derived margins, revenue mixes, YoY changes, segment bridges, and derived FCF. Never write dead Python-computed floats into derived formula cells.
   - Facts only in the Excel workbooks—no editorial narrative.
4. **API Key & Spend Guardrails:**
   - Load `REDUCTO_API_KEY` exclusively from `.env` (never log, print, or commit keys).
   - Enforce a hard client-side fuse (`MAX_CREDITS_PER_RUN = 500`, configurable via env) and cache Parse `job_id`s locally in `.cache/parse_jobs.json` (keyed by SHA-256 of PDF + model name) so iterative Extract tuning never re-parses unnecessarily.

---

## 1. Repository Layout

Scaffold the repository with `uv` (Python 3.12+):

```text
reducto-lp-earnings/
├── .agents/
│   └── skills/
│       ├── reducto-v3-sdk/
│       │   └── SKILL.md
│       └── dx-telemetry-logger/
│           └── SKILL.md
├── .env.example
├── .gitignore
├── Makefile
├── pyproject.toml
├── README.md
├── DX_NOTES.md
├── schemas/
│   ├── __init__.py
│   ├── common.py          # CitedValue[T], BoundingBox, PeriodScope, UnitScale
│   ├── classification.py  # FilingClassification schema
│   ├── financials.py      # Income Statement + EPS + Key Business Metrics
│   ├── segments.py        # Dynamic Segments array + Reconciliation + Category cut
│   ├── cash_flow.py       # OCF, CapEx, FCF + definitions, Liquidity + Restricted MS, Debt
│   └── guidance.py        # Quantitative ranges + FX/Calendar caveats + Qualitative notes
├── src/
│   ├── __init__.py
│   ├── config.py          # Env vars, paths, spend cap fuse, model constants
│   ├── client.py          # Reducto SDK wrapper: upload, cache, jobid://, telemetry
│   ├── pipeline.py        # End-to-end orchestrator (Classify -> Parse -> Extract -> Validate -> Export)
│   ├── validate.py        # Deterministic Decimal accounting checks (PASS/DERIVED/EXPLAINED/FAIL)
│   ├── annotate_pdf.py    # PyMuPDF visual audit highlighter (color-coded bounding boxes)
│   ├── excel_writer.py    # openpyxl writer (single-issuer + master comp workbooks + charts)
│   └── benchmark.py       # 4-way accuracy/latency/cost benchmark (Naive OCR vs r-1-mini vs r-1 vs Deep Extract)
├── tests/
│   ├── fixtures/          # Saved Reducto JSON responses for offline pytest runs
│   ├── test_schemas.py
│   ├── test_validate.py
│   └── test_excel_writer.py
└── out/                   # Git-ignored generated deliverables (committed sample outputs optional in examples/)
    ├── AMZN_Q4_2024.xlsx
    ├── AAPL_FQ3_2024.xlsx
    ├── LP_Portfolio_Comp_Master.xlsx
    ├── AMZN_Audited.pdf
    ├── AAPL_Audited.pdf
    ├── validation_report.json
    ├── benchmark_results.md
    └── run_telemetry.jsonl
```

### Dependencies (`pyproject.toml`)
- Runtime: `reducto>=0.16.0` (verify latest installed/PyPI version and inspect SDK signatures via `python -c "import reducto, inspect; ..."` before coding), `pydantic>=2.7`, `openpyxl>=3.1`, `pymupdf>=1.24`, `python-dotenv>=1.0`, `rich>=13.7`
- Dev: `pytest>=8.2`, `ruff>=0.6`

---

## 2. Workspace Skills for `agy` (Create First in Step 0)

Before writing pipeline code, create these two workspace skill files so every subsequent task adheres to Reducto V3 conventions and logs real DX feedback:

### `.agents/skills/reducto-v3-sdk/SKILL.md`
Include concise instructions covering:
- **SDK Verification First:** Always inspect the installed `reducto` Python SDK signatures (`client.upload`, `client.classify.run`, `client.parse.run`, `client.extract.run`) using Python introspection before writing wrapper methods so parameter names match the exact SDK version.
- **Parse-Once, Extract-Many:** Upload each PDF once (`upload = client.upload(file=Path(...))`), run `parse` once with explicit `model="r-1"`, store `parse_res.job_id`, and pass `input=f"jobid://{job_id}"` to all `extract` calls. Do not use deprecated `/pipeline` code endpoints.
- **Mutually Exclusive Flags:** Never pass chunking options when `citations.enabled=True` in Extract. Never combine `return_citations=True` with `merge_tables=True` in Parse (except in an isolated DX test case to document the `400` error behavior).
- **Normalized Coordinates:** Reducto bbox `{left, top, width, height}` values are `[0.0, 1.0]` ratios of page dimensions; `page` is 1-indexed. Convert to `fitz.Rect(left*W, top*H, (left+width)*W, (top+height)*H)` on `doc[page - 1]`.

### `.agents/skills/dx-telemetry-logger/SKILL.md`
Include concise instructions covering:
- Every time an SDK call exhibits friction (parameter inconsistency, opaque 4xx/422 error, missing Pydantic helper for unwrapping `{value, citations}`, multi-page table split on Apple Note 4 pp. 10-11, missing pre-flight credit estimate on dense pages like Amazon pp. 10-12), append a structured entry to `DX_NOTES.md` with:
  1. `Title & Category` (`End-Customer UX` | `SE POC Velocity` | `SDK/API Ergonomics`)
  2. `Reproducible Evidence` (exact endpoint, payload setting, filing page, observed response)
  3. `Customer / SE Impact`
  4. `Concrete Product Proposal`

---

## 3. Issuer-Agnostic Pydantic Extraction Schemas (`schemas/`)

Design schemas that work identically across `AMZN`, `AAPL`, or any public equity filing.

### 3.1 Provenance & Citation Extraction Pattern (`schemas/common.py`)
When `citations={"enabled": True, "numerical_confidence": True}` is enabled in Reducto Extract, Reducto wraps leaf fields in `{ "value": ..., "citations": [ { "content": ..., "bbox": { "left": ..., "top": ..., "width": ..., "height": ..., "page": ... }, "confidence": ..., "numerical_confidence": ... } ] }`.
- Write a clean recursive unwrapper `unwrap_cited_payload(raw_json)` in `schemas/common.py` that normalizes Reducto's raw response into strongly typed `CitedNumber` / `CitedText` objects:
  - `value: Decimal | None`
  - `raw_text: str | None`
  - `page: int | None`
  - `bbox: tuple[float, float, float, float] | None`
  - `confidence: str | float | None`
  - `numerical_confidence: float | None`

### 3.2 `FilingClassification` (`schemas/classification.py`)
Extract/Classify upfront:
- `company_name: str` (e.g., `"Amazon.com, Inc."`, `"Apple Inc."`)
- `ticker: str` (`"AMZN"`, `"AAPL"`)
- `document_type: Literal["earnings_release", "form_10_q", "form_10_k", "other"]`
- `primary_quarter_label: str` (`"Q4 2024"` vs. `"Fiscal Q3 2024"`)
- `secondary_cumulative_label: str | None` (`"FY 2024"` vs. `"9M FY2024"`)
- `period_end_date: str` (`"2024-12-31"` vs. `"2024-06-29"`)
- `table_column_chronology: Literal["oldest_to_newest", "newest_to_oldest"]`
- `calendar_comparability_note: str | None` (Capture Apple Note 1: FY24 is 52 weeks vs. FY23 53 weeks; Amazon Q1 24 Leap Year +$1.5B note).

### 3.3 `FinancialsSchema` (`schemas/financials.py`)
Prompt Guidance in Field `description`s:
- **Prefer Condensed/Consolidated Statement of Operations tables (in `$ millions`) over rounded headline prose (in `$ billions`).** Also extract headline rounded revenue/operating income into optional reference fields solely to verify headline-vs.-statement rounding tolerance.
- Extract **two period buckets** cleanly: `current_quarter` (plus `prior_year_quarter` and `disclosed_yoy_pct` if printed) and `cumulative_period` (`FY 2024` for Amazon; `Nine Months Ended June 29, 2024` for Apple, plus prior-year cumulative).
- Core P&L fields (all in `$ millions` except per-share and share counts in `thousands` or `millions`—extract explicit `share_count_unit`):
  - `product_net_sales`, `service_net_sales`, `total_net_sales`, `disclosed_net_sales_ex_fx_yoy_pct`, `fx_impact_millions`
  - `cost_of_sales_total` (plus `product_cost_of_sales`, `service_cost_of_sales` if disclosed)
  - `gross_margin_dollars`, `disclosed_gross_margin_pct` (note: Apple discloses GM `$39,678M` on p. 4 and `46.3%` on p. 19; Amazon does not print a labeled "Gross margin" line on p. 6—do not fabricate one if unlabeled, or mark derived if required)
  - Operating expense lines as `opex_breakdown: list[LineItem]` + `total_operating_expenses` (enables exact OpEx sum check!)
  - `operating_income`, `disclosed_operating_margin_pct` (Amazon discloses `11.3%` Q4 / `10.8%` TTM on p. 10; Apple is derived `=Operating Income / Total Net Sales`)
  - `total_non_operating_income_expense`, `pretax_income`, `income_tax_provision`, `disclosed_effective_tax_rate_pct`, `equity_method_investment_net`
  - `net_income`, `eps_basic`, `eps_diluted`, `weighted_avg_shares_basic`, `weighted_avg_shares_diluted`, `shares_unit` (`"millions"` for AMZN, `"thousands"` for AAPL)
- **Key Business Metrics Block (on `Financials`):**
  - `stock_based_compensation_expense`: **CRITICAL DISAMBIGUATION IN DESCRIPTION:** *"Extract expensed stock-based compensation from the Statements of Cash Flows, Supplemental SBC schedule, or SBC Footnote (e.g., Note 9)—NEVER use the APIC credit line from the Statement of Shareholders' Equity, which includes capitalized SBC."* (Expected: AMZN Q4 `$4,995M` vs `$6,319M`, FY `$22,011M` vs `$24,023M`; AAPL Q3 `$2,869M` vs `$2,617M`, 9M `$8,830M` vs `$8,208M`).
  - `operational_kpis: list[OperationalKPI]` (AMZN p. 12: WW paid units YoY `+11%`, Seller unit mix `62%`, WW shipping costs `$28,549M` `+4%`, Employees `1,556,000` `+2%`; AAPL: none of those exist—omit cleanly, include quarterly dividend `$0.25/sh` and Q3 share repurchase volume `138,773` thousand shares / `$26.0B` capital return).
  - `qualitative_highlights: list[CitedHighlight]` (Concise factual bullets only: e.g., AMZN Trainium2, Nova, Project Rainier w/ Anthropic, US Army/Intuit/PayPal AWS wins; AAPL Apple Intelligence announcement, Services growth drivers).

### 3.4 `SegmentsSchema` (`schemas/segments.py`)
- `reportable_segments: list[SegmentMetricRow]` — dynamic list! Each item captures:
  - `segment_name: str` (`North America`, `International`, `AWS` for AMZN; `Americas`, `Europe`, `Greater China`, `Japan`, `Rest of Asia Pacific` for AAPL)
  - `q_net_sales`, `q_prior_net_sales`, `q_disclosed_yoy_pct`, `q_disclosed_ex_fx_yoy_pct`, `q_disclosed_sales_mix_pct`
  - `q_operating_income`, `q_prior_operating_income`, `q_disclosed_operating_margin_pct` (Prompt rule: *"Preserve negative signs for parenthesized operating losses such as `(419)` -> `-419`."*)
  - `cum_net_sales`, `cum_prior_net_sales`, `cum_operating_income`, `cum_prior_operating_income`
- `segment_operating_income_reconciliation: list[ReconciliationLine]` — captures unallocated corporate items bridging `sum(reportable_segments.operating_income)` to `consolidated_operating_income` (Expected for AAPL Note 11 p. 15: Segment total `$35,095M`, `Research and development expense` `-$8,006M`, `Other corporate expenses, net` `-$1,737M` -> Consolidated `$25,352M`; empty list for AMZN where segments sum directly to `$21,203M`).
- `disaggregated_revenue_categories: list[CategoryRevenueRow]` — secondary revenue cut by product/service category:
  - AMZN p. 12 (7 categories: Online stores `$75,556M`, Physical stores `$5,579M`, 3P seller services `$47,485M`, Advertising `$17,288M`, Subscriptions `$11,508M`, AWS `$28,786M`, Other `$1,590M`).
  - AAPL Note 2 p. 9 / MD&A p. 18 (5 categories: iPhone `$39,296M`, Mac `$7,009M`, iPad `$7,162M`, Wearables/Home/Accessories `$8,097M`, Services `$24,213M`).

### 3.5 `CashFlowLiquiditySchema` (`schemas/cash_flow.py`)
- Explicit `period_scope` per metric (`"Q4_3M"`, `"FY_12M"`, `"TTM_12M"`, `"YTD_9M"`). **Prompt rule:** *"If a filing only presents a Nine-Month Cash Flow Statement (as in a Form 10-Q), leave all 3-month/quarterly cash flow fields `null`. Never fabricate or divide by 3."*
- Cash Flow fields:
  - `operating_cash_flow` (AMZN Q4 `$45,636M`, TTM/FY `$115,877M`; AAPL 9M `$91,443M`, Q3 `null`)
  - `gross_capex_ppe_purchases` (AMZN Q4 `$27,834M`, FY `$82,999M`; AAPL 9M `$6,539M`, Q3 `null`)
  - `ppe_sales_and_incentives_proceeds` (AMZN Q4 `$1,782M`, FY `$5,341M`; AAPL `null`)
  - `net_capex_disclosed` (AMZN TTM `$77,658M` on p. 10)
  - `free_cash_flow_variants: list[FCFVariant]` — captures every disclosed FCF line + its **verbatim footnote definition** (AMZN p. 2 & p. 10 fn 3-5: Standard TTM FCF `$38,219M`, FCF less lease principal `$35,507M`, FCF less equipment finance leases `$36,211M`; AAPL `[]` because FCF is not labeled—derive 9M FCF `$91,443M - $6,539M = $84,904M` in Excel with formula and flag `DERIVED`).
  - `cfs_ending_cash_and_restricted_cash` (AMZN `$82,312M` p. 5; AAPL `$26,635M` p. 8)
- Liquidity & Balance Sheet Debt/Lease fields:
  - `bs_cash_and_cash_equivalents` (AMZN `$78,779M` p. 9; AAPL `$25,565M` p. 6)
  - `bs_current_marketable_securities` (AMZN `$22,423M` p. 9; AAPL `$36,236M` p. 6)
  - `bs_non_current_marketable_securities` (AMZN `null`; AAPL `$91,240M` p. 6)
  - `restricted_marketable_securities_amount` + `restricted_securities_footnote` — **CRITICAL PROMPT HINT:** *"Check Financial Instruments / Marketable Securities footnotes (e.g., Note 4 Footnote 2 and Note 6 Income Taxes) for any marketable securities restricted from general use or held in escrow."* (Catches Apple's **`$14,100M` / `$14.1B`** State Aid escrow restriction, yielding `~$138,941M` unrestricted liquidity vs. `$153,041M` gross cash + marketable securities!).
  - `debt_and_lease_obligations`: long-term debt carrying value, current term debt, commercial paper, long-term lease liabilities (AMZN `$78,277M`; AAPL `null`/omitted), period debt repayments, finance lease principal repayments, common stock repurchased (cash flow settled vs. equity trade-date vs. remaining buyback authorization `$114,074M`), dividends paid, and off-balance-sheet purchase commitments (AAPL `$38.4B` manufacturing purchase obligations on p. 20).

### 3.6 `GuidanceSchema` (`schemas/guidance.py`)
- `has_quantitative_guidance: bool` (`True` for AMZN, `False` for AAPL)
- `guidance_period_label: str | None` (`"Q1 2025"`)
- `revenue_guidance_low`, `revenue_guidance_high`, `revenue_yoy_pct_low`, `revenue_yoy_pct_high` (`$151,000M`–`$155,500M` or `$151.0B`–`$155.5B`, `+5%` to `+9%`)
- `operating_income_guidance_low`, `operating_income_guidance_high`, `prior_period_operating_income_benchmark` (`$14,000M`–`$18,000M` vs. `$15,300M` in Q1 2024)
- `fx_and_calendar_assumptions: list[str]` (`~$2.1B` / `150 bps` unfavorable FX headwind; `~$1.5B` Q1 2024 Leap Year net sales comp; assumes no additional acquisitions, restructurings, or legal settlements)
- `qualitative_outlook_and_risks: list[CitedHighlight]` (For AAPL: gross margin volatility commentary p. 19, `$0.25/sh` quarterly dividend + annual increase intent p. 20, ECJ State Aid ruling expected Q4 2024 p. 13, EU DMA investigation potential fine up to 10% of worldwide annual net sales p. 22).

---

## 4. Deterministic Four-State Accounting Validation Engine (`src/validate.py`)

Use Python `decimal.Decimal` everywhere. Never mutate extracted values to hide mismatches. Emit a structured `ValidationResult` per check with status in `{"PASS", "DERIVED", "EXPLAINED_VARIANCE", "FAIL"}`.

### Required Checks for Amazon (`AMZN`)
1. `AMZN_REV_COMPONENTS_Q4`: `Net product sales ($82,226) + Net service sales ($105,566) == Total net sales ($187,792)` -> `PASS`
2. `AMZN_REV_COMPONENTS_FY`: `$272,311 + $365,648 == $637,959` -> `PASS`
3. `AMZN_OPEX_SUM_Q4`: `98,893 + 27,962 + 23,571 + 13,124 + 2,863 + 176 == Total OpEx ($166,589)` -> `PASS` *(Catches the raw PDF column-swap trap on Sales & Marketing!)*
4. `AMZN_OPINC_IDENTITY_Q4`: `Total net sales ($187,792) - Total OpEx ($166,589) == Operating income ($21,203)` -> `PASS`
5. `AMZN_SEG_SALES_SUM_Q4`: `NA ($115,586) + Intl ($43,420) + AWS ($28,786) == Consolidated ($187,792)` -> `PASS`
6. `AMZN_SEG_OPINC_SUM_Q4`: `NA ($9,256) + Intl ($1,315) + AWS ($10,632) == Consolidated ($21,203)` -> `PASS` (Also verify Q4 23 with negative Intl: `6,461 + (-419) + 7,167 == 13,209` -> `PASS`)
7. `AMZN_CATEGORY_SALES_SUM_Q4`: `75,556 + 5,579 + 47,485 + 17,288 + 11,508 + 28,786 + 1,590 == $187,792` -> `PASS` *(3-way revenue tie-out across P&L, Segments, and Supplemental Categories!)*
8. `AMZN_TTM_FCF_IDENTITY`: `TTM OCF ($115,877) - (FY PPE Purchases $82,999 - FY Proceeds $5,341 [$77,658]) == Disclosed TTM FCF ($38,219)` -> `PASS`
9. `AMZN_Q4_FCF_DERIVED`: `Q4 OCF ($45,636) - ($27,834 - $1,782) == $19,584` -> `DERIVED`
10. `AMZN_BS_IDENTITY`: `Total Assets ($624,894) == Total Liabilities ($179,431 + $78,277 + $52,623 + $28,593 = $338,924) + Stockholders' Equity ($285,970)` -> `PASS`
11. `AMZN_CASH_RESTRICTED_BRIDGE`: `CFS Ending Cash ($82,312) vs BS Cash & Equivalents ($78,779)` -> `EXPLAINED_VARIANCE` (`$3,533M` restricted cash included on Cash Flow Statement per GAAP ASC 230).
12. `AMZN_HEADLINE_ROUNDING`: `Headline $187.8B vs Statement $187,792M` (diff `$8M <= $50M` rounding bound) -> `EXPLAINED_VARIANCE`.

### Required Checks for Apple (`AAPL`)
1. `AAPL_REV_COMPONENTS_Q3`: `Products ($61,564) + Services ($24,213) == Total net sales ($85,777)` -> `PASS`
2. `AAPL_GROSS_MARGIN_Q3`: `$85,777 - ($39,803 + $6,296 [$46,099]) == Gross margin ($39,678)` (and matches MD&A Products GM `$21,761` + Services GM `$17,917`) -> `PASS`
3. `AAPL_OPINC_AND_PRETAX_Q3`: `Gross margin ($39,678) - (R&D $8,006 + SG&A $6,320 [$14,326]) == Operating income ($25,352)`, and `$25,352 + Other income ($142) == Pre-tax income ($25,494)` -> `PASS` *(Catches the raw PDF column-swap trap on Other income `142` vs `(265)`!)*
4. `AAPL_EPS_RECONCILIATION_Q3`: `Net income ($21,448M) * 1000 / Diluted shares (15,348,175k) == $1.3974 -> $1.40` (and `Basic 15,287,521k + Dilutive 60,654k == 15,348,175k`) -> `PASS`
5. `AAPL_SEG_SALES_SUM_Q3`: `37,678 + 21,884 + 14,728 + 5,097 + 6,390 == $85,777` -> `PASS`
6. `AAPL_CATEGORY_SALES_SUM_Q3`: `39,296 + 7,009 + 7,162 + 8,097 + 24,213 == $85,777` -> `PASS`
7. `AAPL_SEG_OPINC_BRIDGE_Q3`: Naive segment sum `$35,095 != $25,352`, bridged via `$35,095 - $8,006 (R&D) - $1,737 (Other corporate) == $25,352` -> `EXPLAINED_VARIANCE` (Reconciled via Note 11).
8. `AAPL_BS_IDENTITY`: `Current Assets ($125,435) + Non-Current Assets ($206,177) == Total Assets ($331,612) == Total Liabilities ($264,904) + Equity ($66,708)` -> `PASS`
9. `AAPL_TERM_DEBT_FOOTNOTE_TIE`: `Current term debt ($12,114) + Non-current term debt ($86,196) == $98,310M` vs Note 7 `$98.3B` -> `PASS`
10. `AAPL_LIQUIDITY_RESTRICTED_SECURITIES`: Gross Cash + Marketable Securities `$25,565 + $36,236 + $91,240 == $153,041M` less `$14,100M` restricted escrow (Note 4 fn 2 / Note 6) == `~$138,941M` unrestricted -> `EXPLAINED_VARIANCE`
11. `AAPL_CASH_RESTRICTED_BRIDGE`: `CFS Ending Cash ($26,635) vs BS Cash & Equivalents ($25,565)` -> `EXPLAINED_VARIANCE` (`$1,070M` restricted cash).
12. `AAPL_9M_FCF_DERIVED`: `9M OCF ($91,443) - 9M PPE Payments ($6,539) == $84,904M` (Quarterly FCF omitted) -> `DERIVED`.

---

## 5. Visual Audit PDFs & Institutional Excel Workbooks

### 5.1 Annotated Audit PDFs (`src/annotate_pdf.py`)
For each processed PDF, generate `out/{TICKER}_Audited.pdf` using `fitz` (`PyMuPDF`):
- Draw semi-transparent stroke + light fill rectangles for every extracted `CitedNumber` / `CitedText`:
  - **Green (`#16A34A`)**: Primary statement / table figures that passed deterministic tie-outs.
  - **Amber (`#D97706`)**: Reconciled variance / footnote restriction items (e.g., Apple Note 4 `$14.1B` escrow, Note 11 R&D/Corporate bridge, CFS restricted cash).
  - **Blue (`#2563EB`)**: Forward guidance & operational KPIs.
- Add a tiny tag label or PDF popup annotation (`page.add_rect_annot` with `info={"title": "Reducto Verified", "content": f"{metric_name}: {value} (conf={numerical_confidence})"}`) so hovering any highlighted box in a PDF viewer shows the exact schema field name and confidence score.

### 5.2 Excel Workbooks (`src/excel_writer.py`)
Generate **three** workbooks from the exact same data model:
1. `out/AMZN_Q4_2024.xlsx`
2. `out/AAPL_FQ3_2024.xlsx`
3. `out/LP_Portfolio_Comp_Master.xlsx` (contains a `Company` / `Ticker` column + AutoFilter across all 5 tabs, keeping fiscal period labels explicit so periods are never conflated).

#### Required Styling & Formula Conventions
- **Exact 5 Tabs:** `Financials`, `Segments`, `Cash Flow`, `Guidance`, `Notes`.
- **Typography & Number Formats:** Font `Calibri` or `Inter` 10pt; freeze header panes; hide gridlines or use subtle `#E5E7EB` borders; currency `#,##0;(#,##0);"-"`, percentages `0.0%`, EPS `$0.00`.
- **Live Formulas vs. Literal Inputs:**
  - Extracted literals -> Blue font (`#0000FF`), attached `openpyxl.comments.Comment` showing `"Source: {filename} p.{page}\nSnippet: {raw_text}\nConfidence: {conf}"`, and a clickable Citation column linking to `./{TICKER}_Audited.pdf#page={page}` (plus `Studio Job URL` on `Notes`).
  - Derived metrics -> Black font (`#000000`) using **dynamic Excel cell formulas** (`=IFERROR((D6-E6)/ABS(E6), "N/A")` for YoY %, with special formula guard `=IF(AND(E6<0,D6>0),"Loss-to-Profit", ...)` for sign flips like Amazon International; `=D12/D6` for operating margin %; `=D6/$D$9` for segment revenue mix %; `=SUM(D6:D8)` for segment subtotals + Apple reconciliation bridge `=D11+D12+D13`; `=D6-D7` for derived 9M/Q4 FCF).
- **Native Charts (`openpyxl.chart.BarChart`), 1–2 per visual sheet (never cross-plotting AMZN and AAPL as one series):**
  - `Financials`: Revenue & Operating Income YoY comparison bar chart.
  - `Segments`: Segment Net Sales & Operating Income grouped bar chart (highlighting AWS margin engine for AMZN; Geographic + Product Category breakdown for AAPL).
  - `Cash Flow`: Operating Cash Flow vs. CapEx vs. Free Cash Flow bar chart (TTM & Q4 for AMZN; 9M YTD for AAPL).
- **`Notes` Tab Structure:**
  1. Filing Metadata & Reducto Job Provenance (`job_id`, `studio_link`, model `r-1`, run timestamp, credits consumed).
  2. Accounting & Definitions Table (FCF definitions, 52- vs. 53-week calendar note, Leap Year note).
  3. Automated Reconciliation Audit Summary (`PASS` / `DERIVED` / `EXPLAINED_VARIANCE` table with exact variance explanations: Restricted Cash on CFS vs. BS, Apple `$14.1B` EU State Aid restricted marketable securities, Apple `$9,743M` unallocated R&D/Corporate segment bridge).
  4. Intentionally Omitted Fields Log (listing every omitted Apple field and why it is absent from a Form 10-Q).

---

## 6. 4-Way Cost & Accuracy Benchmark (`src/benchmark.py`)

Build a standalone CLI command (`uv run python -m src.benchmark`) that evaluates the 41 pages across four tiers and writes `out/benchmark_results.md`:
1. **Tier 0 — Naive PDF Text Extraction (`PyMuPDF` `page.get_text("text")`):** Deterministically demonstrate and score the exact table-column failures on Apple p. 4 (`Other income` `142` vs `(265)`, Total Net Sales `81,797` vs `85,777`, Basic shares `15,697,614` vs `15,287,521`), Amazon p. 6 (`Sales & marketing` `13,124` vs `12,902` breaking OpEx tie-out), and Amazon pp. 10–12 (`$` -> `S` kerning + 6-quarter header drift).
2. **Tier 1 — Reducto `r-1-mini` + Standard Extract** (`$1/1k` parse baseline).
3. **Tier 2 — Reducto `r-1` + Standard Extract** (`$20/1k` extract list baseline, parse included).
4. **Tier 3 — Reducto `r-1` + `deep_extract=True`** (`$40/1k` list baseline) with accounting self-verification prompt on the dense tables (Amazon pp. 10–12 and Apple pp. 10–11, 15).

Output a clean markdown comparison table showing: **Model Tier | Accounting Checks Passed (X/24) | Wall-Clock Latency (s) | Credits Used | Implied List Cost ($/Filing)**. Also run one isolated negative test calling Parse with `merge_tables=True` + `return_citations=True` on Apple pp. 10–11, catch the `400` error gracefully, and log the finding to `DX_NOTES.md`.

---

## 7. Step-by-Step Execution Order & Verification Gates

Execute in strict sequence and verify each gate before advancing:

- **Phase 1 — Bootstrap & Skills (15 min):**
  - Initialize `uv` project, `.gitignore` (`.env`, `.cache/`, `out/`, `__pycache__/`), `.agents/skills/`, and `config.py`.
  - Gate 1: Verify `REDUCTO_API_KEY` loads from `.env` and inspect installed `reducto` SDK method signatures via Python introspection.
- **Phase 2 — Classify, Parse-Once Cache, & Telemetry Wrapper (30 min):**
  - Implement `src/client.py` with SHA-256 job caching, spend-cap fuse, and JSONL telemetry (`out/run_telemetry.jsonl`).
  - Run Classify and Parse (`model="r-1"`) once on both PDFs; save raw parse outputs to `.cache/` and inspect table rendering on Amazon pp. 6, 8, 10–12 and Apple pp. 4, 6, 8, 10–11, 15, 17–20.
  - Gate 2: Both Parse `job_id`s cached; `< 100` credits spent.
- **Phase 3 — Schemas, `jobid://` Extraction, & Fixture Capture (60 min):**
  - Implement `schemas/` and run modular `client.extract.run(input=f"jobid://{job_id}", ...)` calls with citations and numerical confidence enabled.
  - Save sanitized extraction responses to `tests/fixtures/amzn_extracted.json` and `tests/fixtures/aapl_extracted.json`.
  - Gate 3: All schema models validate cleanly via Pydantic v2.
- **Phase 4 — Validation Engine & Visual Audit PDFs (45 min):**
  - Implement `src/validate.py` and `src/annotate_pdf.py`.
  - Gate 4: Zero `FAIL` checks on both `AMZN` and `AAPL` (all 24 checks resolve to `PASS`, `DERIVED`, or `EXPLAINED_VARIANCE`); `AMZN_Audited.pdf` and `AAPL_Audited.pdf` highlight the exact table cells in the right places (spot-check page 1 and 1-indexed alignment!).
- **Phase 5 — Institutional Excel Writer (45 min):**
  - Implement `src/excel_writer.py` generating `AMZN_Q4_2024.xlsx`, `AAPL_FQ3_2024.xlsx`, and `LP_Portfolio_Comp_Master.xlsx`.
  - Gate 5: Programmatically reload all three `.xlsx` files with `openpyxl(data_only=False)` in `pytest` to assert exact sheet names, presence of `=` formulas on every derived row, blue/black font styling, comments, hyperlinks, and charts.
- **Phase 6 — Benchmark, Offline `pytest` Suite, `DX_NOTES.md`, & `README.md` (45 min):**
  - Run `src/benchmark.py` once (verify total project credit spend stays well under 500 of the 15,000 credits).
  - Ensure `uv run pytest` passes 100% offline with `REDUCTO_API_KEY=""` unset.
  - Finalize `DX_NOTES.md` (8–12 verified, evidence-backed items organized into End-Customer UX, SE POC Velocity, and SDK Ergonomics) and `README.md` (1-command run, architecture diagram, reconciliation summary, measured credit cost).
