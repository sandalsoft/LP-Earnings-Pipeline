# Reducto LP Quarterly Earnings Automation Pipeline

Production-grade, issuer-agnostic financial extraction, deterministic `Decimal` accounting reconciliation, pixel-aligned visual audit PDFs, and Wall Street Excel workbooks powered by the **Reducto V3 Python SDK (`reductoai==0.27.0`)**.

---

## 1. Quick Start (One-Command Run)

```bash
# 1. Install Python 3.12 dependencies via uv
make sync

# 2. Configure Reducto API key in .env (never committed)
cp .env.example .env
# Edit .env and set REDUCTO_API_KEY=...

# 3. Run full Classify -> Parse-Once (r-1) -> Cited jobid:// Extract -> Validate -> Audit PDF + Excel pipeline
make run

# 4. Run 100% offline test suite (unsets REDUCTO_API_KEY to guarantee zero network dependency)
make test

# 5. Run 4-way accuracy, latency, and cost benchmark (PyMuPDF vs. r-1-mini vs. r-1 vs. Deep Extract)
make benchmark
```

You can also regenerate all Excel workbooks and annotated PDFs completely offline from the captured Reducto fixtures:

```bash
uv run python -m src.pipeline --offline-fixtures
```

---

## 2. Portfolio Discovery & Safety Guarantees

The sample packet contains **two distinct issuers, two filing types, and two fiscal calendars**:

| Source PDF | Issuer | Filing Type | Primary & Cumulative Scope | Column Chronology | Pages |
|---|---|---|---|---|---:|
| `AMZN-Q4-2024-Earnings-Release.pdf` | **Amazon.com, Inc. (`AMZN`)** | Q4 & FY 2024 Earnings Release | `Q4 2024` & `FY 2024` (ended `2024-12-31`) | Oldest → Newest (`2023 -> 2024`) | 13 |
| `_10-Q-Q3-2024-As-Filed.pdf` | **Apple Inc. (`AAPL`)** | SEC Form 10-Q | `Fiscal Q3 2024` & `9M FY2024` (ended `2024-06-29`) | Newest → Oldest (`2024 -> 2023`) | 28 |

### Non-Negotiable Pipeline Invariants
1. **Zero Cross-Issuer Blending:** Every figure is scoped by issuer, filing type, and explicit fiscal period label (`Q4 2024` vs. `Fiscal Q3 2024`). Charts never plot Amazon and Apple as a single series.
2. **Issuer-Agnostic Dynamic Schemas (`schemas/`):** Reportable segments (`North America / International / AWS` vs. `Americas / Europe / Greater China / Japan / Rest of Asia Pacific`), corporate segment bridges (Apple Note 11 `-$8,006M` R&D and `-$1,737M` corporate expenses), and disaggregated product categories (`7` Amazon categories vs. `5` Apple categories) are modeled as dynamic arrays.
3. **Zero Hallucination on Undisclosed 10-Q Data:** Apple's Form 10-Q only reports **Nine-Month YTD** cash flows and contains no quantitative next-quarter guidance, lease liability breakout, unit shipment counts, or employee headcount. All missing metrics remain `null`/blank and are logged with explicit reasons on the `Notes` worksheet.
4. **Wall Street Workbook Standards (`src/excel_writer.py`):**
   - Exact 5 required tabs in every workbook: `Financials` (with `Key Business Metrics` at bottom), `Segments`, `Cash Flow`, `Guidance`, `Notes`.
   - **Blue font (`#0000FF`)** + hover cell provenance comments (`Source PDF + page + verbatim snippet + granular extract confidence`) + clickable `./{TICKER}_Audited.pdf#page=N` links for Reducto-extracted literals.
   - **Black font (`#000000`)** + **live Excel formulas** (`=SUM(...)`, `=IFERROR(...)`, and `Loss-to-Profit` sign-flip guards for cases like Amazon International flipping from `-$419M` in Q4 23 to `+$1,315M` in Q4 24) on every derived row.

---

## 3. Architecture

```mermaid
flowchart LR
    PDFs["Input PDFs\n(AMZN 13pp, AAPL 28pp)"] --> Classify["Reducto Classify\n(earnings_release vs form_10_q)"]
    Classify --> Parse["Reducto Parse (model='r-1')\nParse-Once SHA-256 Cache"]
    Parse -->|"jobid://{job_id}"| Pass1["Cited Extract Pass 1\nClassification + Financials + Guidance"]
    Parse -->|"jobid://{job_id}"| Pass2["Cited Extract Pass 2\nSegments + Cash Flow & Liquidity"]
    Pass1 --> Unwrap["Pydantic v2 Unwrapper\nCitedNumber / CitedText + BBox"]
    Pass2 --> Unwrap
    Unwrap --> Validate["4-State Decimal Validator\n35 Accounting Tie-Outs"]
    Validate --> AuditPDF["PyMuPDF Visual Audit PDFs\nGreen / Amber / Blue BBoxes"]
    Validate --> Excel["Institutional Excel Writer\nAMZN, AAPL & Master Comp .xlsx"]
```

---

## 4. Deterministic 35-Check Accounting Reconciliation Summary

All **35 deterministic `Decimal` checks** (`19` Amazon + `16` Apple) resolve cleanly with **`0 FAIL`** (`out/validation_report.json`):

| Issuer | `PASS` | `DERIVED` | `EXPLAINED_VARIANCE` | `FAIL` | Key Reconciled GAAP Variances & Highlights |
|---|---:|---:|---:|---:|---|
| **Amazon (`AMZN`)** | **16** | **1** | **2** | **0** | 3-way `$187,792M` Q4 revenue tie-out (P&L, 3 Segments, 7 Supplemental Categories) + FY revenue/segment tie-outs; 6-line OpEx sum `$166,589M`; Net Income bridges (Q4 & FY); Balance Sheet identity; TTM & prior-year FCF identities + FCF variants 2 & 3; Derived Q4 FCF `$19,584M`; ASC 230 Restricted Cash bridge (`$82,312M` CFS vs. `$78,779M` BS = `$3,533M`); Headline `$187.8B` vs. `$187,792M` (`$8M` rounding). |
| **Apple (`AAPL`)** | **11** | **1** | **4** | **0** | 3-way `$85,777M` Q3 revenue tie-out (P&L, 5 Geographic Segments, 5 Product Categories) + 9M segment sales tie-out; Gross Margin `$39,678M` (matches MD&A Products `$21,761M` + Services `$17,917M`); Diluted EPS `$1.40` & Note 10 share bridge (`15,287,521k + 60,654k = 15,348,175k`); Net Income bridges (Q3 & 9M); Balance Sheet & Term Debt footnote tie-outs; Note 11 Segment OpInc bridges (both Q3 `-$8,006M` R&D / `-$1,737M` Corp and 9M cumulative); Note 4 fn 2 / Note 6 `$14,100M` EU State Aid restricted escrow (`$153,041M` gross -> `~$138,941M` unrestricted); ASC 230 Restricted Cash (`$1,070M`); Derived 9M FCF `$84,904M` (3M cash flows omitted). |

---

## 5. Measured Multi-Way Benchmark & Credit Spend (`out/benchmark_results.md`)

*(Scored against all **35 `Decimal` accounting checks**: `19` AMZN + `16` AAPL.)*

| Model / Approach | Accounting Checks Passed | AMZN | AAPL | Cold Latency (s) | Credits / API Cost | Implied List Cost ($/Filing Avg) |
|---|---:|---:|---:|---:|---:|---:|
| **Tier 0:** Naive PDF Text (`PyMuPDF` `get_text`) | **4 / 35** | 3/19 | 1/16 | `0.10s` | `0.00` | `$0.000` |
| **Cloud OCR:** AWS Textract (`TABLES` alone) | **0 / 35** *(raw grids)* | 0/19 | 0/16 | `16.20s` | `$0.62` AWS | `$0.308` *(+ LLM/glue)* |
| **Frontier LLM:** Claude Opus 5.5 *(prompt-only)* | **34 / 34** *(schema drift, 0 bboxes)* | 18/18 | 16/16 | `127.20s` | `$1.12` Anthropic | `$0.561` |
| **Tier 1:** Reducto `r-1-mini` + Standard Extract | **35 / 35** | 19/19 | 16/16 | `87.39s` | `177.10` cr. | `$0.430` (`$0.86` / 41 pp.) |
| **Tier 2:** Reducto `r-1` + Standard Extract *(Prod)* | **35 / 35** | **19/19** | **16/16** | `86.26s` | `209.5–214.0` cr. | **`$0.410`** (`$0.82` / 41 pp.) |
| **Tier 3:** Reducto `r-1` + `deep_extract=True` *(Dense pp.)* | **35 / 35** | 19/19 | 16/16 | `166.60s` | `24.00` cr.* | `$0.820` (`$1.64` / 41 pp.) |

*\*Tier 3 ran `deep_extract=True` targeted to the 6 densest multi-period/footnote pages (Amazon pp. 10–12 & Apple pp. 10–11, 15 = `24.0` credits) and confirmed 100% parity with Standard Extract, proving Tier 2 (`r-1` + Standard Extract) delivers full accuracy at half the per-page list cost and ~2x faster latency.*

- **Total Project Credit Spend (All Development + Production + Benchmark Runs):** **`596.1` credits** out of `15,000` (`< 4.0%` of workspace budget, enforced by client-side `MAX_CREDITS_PER_RUN=500` fuse in `src/client.py`).

---

## 6. Generated Deliverables (`out/`)

- `out/AMZN_Q4_2024.xlsx` — Amazon Q4 & FY 2024 institutional 5-tab workbook with charts, blue inputs, black live formulas, hover citations, and PDF links.
- `out/AAPL_FQ3_2024.xlsx` — Apple Fiscal Q3 2024 Form 10-Q institutional 5-tab workbook with Note 11 segment bridge, `$14.1B` escrow liquidity adjustment, and 10-Q omission audit log.
- `out/LP_Portfolio_Comp_Master.xlsx` — Unified multi-issuer comparable workbook with `Company` / `Ticker` columns, `AutoFilter` across all 5 presentation tabs, and the live-formula `BI_Fact_Feed` (`tbl_Verified_KPIs`) star-schema tab.
- `out/lp_verified_kpis.parquet` — Approval-gated ZSTD Parquet dataset automatically exported from `tbl_Verified_KPIs` via DuckDB (quarantining any `FAIL` or `REJECTED` metric).
- `out/AMZN_Audited.pdf` & `out/AAPL_Audited.pdf` — Visual audit PDFs with 523 combined color-coded bounding boxes (`268` AMZN + `255` AAPL; `Green` = verified primary tie-outs, `Amber` = reconciled GAAP variances/footnotes, `Blue` = forward guidance & KPIs).
- `out/validation_report.json` — Machine-readable 35-check `Decimal` accounting audit output.
- `out/bundle_audit_report.json`, `out/workbook_audit_report.json`, & `out/unified_audit_report.json` — Pre-render bundle, post-render workbook, and unified audit gate reports.
- `out/benchmark_results.md` — 4-tier accuracy, latency, and credit benchmark + negative DX test report.
- `out/run_telemetry.jsonl` — Per-call Reducto job ID, duration, page count, and credit ledger.
- `DX_NOTES.md` — 11 verified product, SDK, and SE workflow recommendations.

---

## 7. Approval-Gated Internal Dashboard Bridge (Options A, B & C)

1. **Option A — Dual-Plane Workbook (`BI_Fact_Feed` / `tbl_Verified_KPIs`):**
   - Every workbook adds a 14-column star-schema Excel Named Table (`tbl_Verified_KPIs` on `BI_Fact_Feed`, configurable via `BI_FEED_VISIBILITY=visible|hidden`) whose `value_millions` and `yoy_pct` cells link via live cross-sheet `=` formulas (`=Financials!E8`, `='Cash Flow'!H26`) to analyst-reviewed cells.
   - Analysts can edit exceptions in Excel or toggle `signoff_status` (`APPROVED`, `PENDING_REVIEW`, `REJECTED`), and downstream connectors inherit approved numbers automatically.
2. **Option B — FastAPI + DuckDB BI & Visual Tooltip Shim (`make serve-bi`):**
   - `GET /api/v1/kpis?format=json|csv|parquet` — Approval-gated feed for Power BI (`Get Data -> From Web`), Tableau, or Snowflake (`out/lp_verified_kpis.parquet`), strictly quarantining `audit_state == "FAIL"` and `signoff_status == "REJECTED"`.
   - `GET /api/v1/citation-crop/{ticker}/{metric_id}.png` — On-the-fly 2x Retina `PyMuPDF` crop of the cited filing table row / footnote + colored bounding box (e.g., `/api/v1/citation-crop/AAPL/unrestricted_liquidity.png` renders Apple Note 4 p. 11's `$14.1B` State Aid escrow footnote inside Power BI / Tableau hover tooltips).
   - `POST /api/v1/webhooks/workbook-approved` — Phase 2 enterprise approval webhook paired with Reducto's `@reductoai/xlsx` / `@reductoai/xlsx-editor` reference adapter ([sync_bespoke_model.ts](integrations/reducto_xlsx_sync/sync_bespoke_model.ts)).
3. **Option C — Read-Only MCP Tool Wrapper (`make serve-mcp`):**
   - Runs `uv run python -m src.mcp_verified_kpis` (`stdio` or `--transport streamable-http`) exposing `query_verified_kpis`, sandboxed read-only DuckDB `query_verified_sql`, and inline `get_citation_crop` PNG proof for Claude, ChatGPT Enterprise, and Copilot.
