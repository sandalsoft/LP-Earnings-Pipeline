# Implementation Plan: Approval-Gated Workbook → Internal Dashboard Bridge (Options A, B & C)

## Executive Architecture & Institutional Design Thesis

Institutional Limited Partners place Excel *between* raw filings and internal BI platforms (Power BI, Tableau, Snowflake, Hex) because **unreviewed AI output cannot enter an Investment Committee (IC) dashboard**. Excel serves as the analyst's **human sign-off control plane**, yet Wall Street presentation conventions (multi-period side-by-side blocks, section banners, spacer rows) break standard BI connectors.

This plan bridges both worlds without sacrificing a single existing pipeline guarantee by introducing a **Dual-Plane Workbook → DuckDB/Parquet → FastAPI + Visual Provenance + Read-Only MCP** architecture on top of the existing Reducto V3 pipeline ([pipeline.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/pipeline.py#L49-L178)).

```mermaid
flowchart LR
    subgraph ReductoPipeline["1. Existing Two-Gate Pipeline"]
        PDF["Source PDFs\nAMZN 13pp | AAPL 28pp"] --> Extract["Reducto V3 Parse + Cited Extract\n+ Gate 1 Decimal Tie-Outs"]
        Extract --> AuditPDF["PyMuPDF Visual Audit PDFs\nout/{TICKER}_Audited.pdf"]
        Extract --> HumanTabs["Plane 1: 5 Analyst Tabs\nFinancials | Segments | Cash Flow | Guidance | Notes"]
    end

    subgraph OptionA["2. Option A: Dual-Plane Workbook"]
        HumanTabs -->|"Live '=' Cross-Sheet Formulas"| BIFeed["Plane 2: BI_Fact_Feed Tab\nExcel ListObject tbl_Verified_KPIs"]
    end

    subgraph OptionB["3. Option B: FastAPI + DuckDB Shim"]
        BIFeed -->|"Cross-Sheet Formula Eval\n+ mtime Auto-Reload"| Duck["DuckDB Engine\nkpis_all -> v_verified_kpis"]
        Duck -->|"Quarantines audit_state == FAIL"| Parquet["Auto-Export\nout/lp_verified_kpis.parquet"]
        Duck --> KPIAPI["GET /api/v1/kpis?format=json|csv|parquet"]
        AuditPDF --> CropAPI["GET /api/v1/citation-crop/{ticker}/{metric_id}.png\n2x Retina Row + BBox Tooltip"]
        XlsxSDK["Phase 2: @reductoai/xlsx-editor\nApprove Button"] -->|"POST /api/v1/webhooks/workbook-approved"| Duck
    end

    subgraph OptionC["4. Option C: Read-Only MCP"]
        Duck --> MCP["FastMCP Server (src/mcp_verified_kpis.py)\nquery_verified_kpis + get_citation_crop"]
        CropAPI --> MCP
    end
```

> [!IMPORTANT]
> **Critical Codebase Integration Invariants Discovered During Audit:**
> 1. **Cross-Sheet Formula Evaluation in Gate 2:** [ExcelSheetEvaluator](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L280-L496) currently evaluates intra-sheet references (`E8`) only. Because `openpyxl` writes formula strings (`=Financials!E8`, `='Cash Flow'!H24`) without cached `<v>` values until saved by desktop Excel, extending `ExcelSheetEvaluator` to resolve cross-sheet references enables **both** Gate 2 pre-publish validation ([publish_validated_workbook](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L1694-L1741)) **and** headless formula evaluation inside `src/dashboard_shim.py` on Linux/macOS/CI without requiring LibreOffice or desktop Excel.
> 2. **Color Discipline & Cross-Tab Audit Hygiene:** [audit_openpyxl_workbook](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L1483-L1551) enforces blue `#0000FF` font on every numeric literal cell (`r >= 5`) except on `Notes`, and [_audit_cross_tab_metric_consistency](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L3050-L3122) scans worksheets for repeated metrics. Scoping those presentation checks to the 5 human tabs while adding a dedicated `_audit_bi_fact_feed_sheet` validator keeps `make audit` at `0` open errors and `0` false warnings.
> 3. **Typed Numeric `yoy_pct` in Parquet/DuckDB:** Excel YoY formulas on zero-crossing rows (e.g., Amazon International `-$419M` → `+$1,315M`) evaluate to `"Loss-to-Profit"`. Splitting evaluated output in DuckDB/Parquet into `yoy_pct: DOUBLE | NULL` and `yoy_status: VARCHAR` (`"NUMERIC"`, `"Loss-to-Profit"`, `"Profit-to-Loss"`) prevents mixed string/float values from degrading `yoy_pct` to `VARCHAR` in Power BI and Snowflake.

---

## Option A: Dual-Plane Workbook (`BI_Fact_Feed` Tab & `tbl_Verified_KPIs` Live-Formula Table)

### A.1 Schema & OpenXML `ListObject` Specification

Add a 6th machine-normalized worksheet `BI_Fact_Feed` containing a formal OpenXML Named Table `tbl_Verified_KPIs` (`openpyxl.worksheet.table.Table`) across all three generated workbooks (`AMZN_Q4_2024.xlsx`, `AAPL_FQ3_2024.xlsx`, and `LP_Portfolio_Comp_Master.xlsx`), with Row 1 as the flat header row (`A1:N{last_row}`) and `freeze_panes = "A2"`.

| Col | Column Name | Excel Value / Formula Type | Format / Example (`AAPL` Unrestricted Liquidity) | Purpose |
|---:|---|---|---|---|
| `A` | `ticker` | String literal | `"AAPL"` | Partition & filter key across portfolio holdings |
| `B` | `period_end` | ISO-8601 date string | `"2024-06-29"` | Standardized time-series join key (`cls.period_end_date`) |
| `C` | `fiscal_label` | String literal | `"Fiscal Q3 2024"` / `"As of 2024-06-29"` | Human-readable period header from source filing |
| `D` | `period_scope` | Enum string | `"3M"` \| `"9M"` \| `"FY"` \| `"TTM"` \| `"POINT_IN_TIME"` \| `"FORWARD_3M"` | Prevents mixing 3M, 9M YTD, FY, and TTM scopes in BI aggregations |
| `E` | `statement_tab` | String literal | `"Financials"` \| `"Segments"` \| `"Cash Flow"` \| `"Guidance"` | Source worksheet in the Human Sign-Off Plane |
| `F` | `metric_id` | Canonical `snake_case` ID | `"unrestricted_liquidity"` | Stable primary metric key across quarters and issuers |
| `G` | `value_millions` | **Live `=` formula** (`#000000`) | `='Cash Flow'!H26` (`138941.0`) | Live pointer to analyst-reviewed cell (`*1000` if source row is `$B`) |
| `H` | `unit` | Normalized unit code | `"USD_M"` \| `"PCT"` \| `"USD_PER_SHARE"` \| `"SHARES_M"` \| `"COUNT"` | Explicit scale discriminator for BI measures |
| `I` | `yoy_pct` | **Live `=` formula** (`#000000`) | `='Cash Flow'!J26` (`-0.032`) or blank | Live pointer to reviewed YoY / comparative `%` cell |
| `J` | `audit_state` | 4-state reconciliation tag | `"PASS"` \| `"DERIVED"` \| `"EXPLAINED"` \| `"FAIL"` | Mapped from [BundleValidationReport](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/validate.py#L39-L67) (`EXPLAINED_VARIANCE` → `EXPLAINED`) |
| `K` | `numerical_confidence` | Float literal (`0.000` fmt) | `0.979` (blank when pure unanchored `DERIVED`) | Reducto V3 `granular_confidence.extract_confidence` |
| `L` | `source_page` | Integer literal (`0` fmt) | `11` | 1-indexed PDF page in `{TICKER}_Audited.pdf` |
| `M` | `bbox_coords` | CSV-safe 4-float string | `"0.138889,0.446338,0.720588,0.033460"` | Normalized `[0,1]` `left,top,width,height` for tooltip cropping |
| `N` | `signoff_status` | Validated dropdown string | `"APPROVED"` \| `"PENDING_REVIEW"` \| `"REJECTED"` | Unlocked analyst control column (`DataValidation` list dropdown) |

### A.2 Compile-Time Cell Anchor Capture (`FactFeedAnchor`)

Rather than scraping rendered worksheets post-hoc by label heuristics, collect exact cell coordinates at write time inside [excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py):

1. **Define `FactFeedAnchor` dataclass in [excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py):**
   - Fields: `ticker`, `period_end`, `fiscal_label`, `period_scope`, `statement_tab`, `metric_id`, `value_cell_coord` (e.g., `"E8"`), `value_scale_factor` (`1` or `1000` for `$B` rows), `unit`, `yoy_cell_coord` (e.g., `"H8"` or `None`), `default_audit_state`, `check_id` (optional link to [ValidationResult.check_id](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/validate.py#L28)), `primary_citation` (`CitedNumber | CitedText | None`), `context_citation` (optional wider paragraph citation such as `cf.restricted_securities_footnote`).
2. **Emit anchors from the four statement builders:**
   - [_populate_financials_sheet](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L356-L785): Emit current-quarter (`3M`, Col `E` + YoY Col `H`) and cumulative (`FY` for `AMZN`, `9M` for `AAPL`, Col `I` + Cum YoY Col `K`) anchors for core P&L lines, margins, constant-currency lines, EPS, normalized diluted shares (`SHARES_M`), and operational KPIs (`metric_id = f"kpi_{slugify(k.metric_name)}"`).
   - [_populate_segments_sheet](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L1189-L1599): Emit per-segment Net Sales, Operating Income, Operating Margin, Sales Mix, Note 11 corporate reconciling items (`segment_reconciling_*`, `audit_state="EXPLAINED"`), and disaggregated product/service category rows across `3M` and cumulative (`FY`/`9M`) scopes.
   - [_populate_cash_flow_sheet](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L1601-L2139): Emit `3M` (when `cf.has_quarterly_cash_flow_column` is `True`; omitted cleanly for Apple's 9M-only Form 10-Q!), `FY`/`9M`, `TTM` (management FCF variants), and `POINT_IN_TIME` liquidity/debt metrics.
     - **Footnote Provenance Union for Reconciled Bridges:** On Apple's [Unrestricted Cash & Marketable Securities Liquidity](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L2028-L2053) (`metric_id="unrestricted_liquidity"`, `='Cash Flow'!H{unrestr_row}` = `$138,941M`), bind `primary_citation = cf.restricted_marketable_securities_amount` and `context_citation = cf.restricted_securities_footnote` (Note 4, p. 11) and union their bounding boxes so `bbox_coords` frames the full `$14.1 billion` State Aid escrow footnote.
   - [_populate_guidance_sheet](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L2141-L2262): Emit `FORWARD_3M` anchors for guidance low, high, and midpoint (`revenue_guidance_midpoint`, `operating_income_guidance_midpoint`) when `g.has_quantitative_guidance` is `True`.
3. **Render `_populate_bi_fact_feed_sheet`:**
   - Format sheet references safely (`f"'{tab}'!{coord}"` whenever `tab` contains spaces such as `'Cash Flow'!H26`, else `f"{tab}!{coord}"`).
   - Resolve `audit_state` dynamically against `BundleValidationReport`: if a linked `ValidationResult` has `status == "FAIL"`, set `audit_state = "FAIL"` and `signoff_status = "QUARANTINED"`; otherwise map `"EXPLAINED_VARIANCE" -> "EXPLAINED"` and default `signoff_status` to `"APPROVED"` on clean `PASS`/`DERIVED`/`EXPLAINED` rows (with Excel dropdown `"APPROVED,PENDING_REVIEW,REJECTED"` so analysts can downgrade or gate any row).
   - Register `openpyxl.worksheet.table.Table(displayName="tbl_Verified_KPIs", ref=f"A1:N{last_row}")`.
   - Support configurable `bi_feed_sheet_state: Literal["visible", "hidden"] = "visible"` in [build_issuer_workbook](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L2549-L2574), [build_master_comp_workbook](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L2588-L2610), and [PipelineConfig](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/config.py#L45-L57) (`BI_FEED_VISIBILITY=visible|hidden`). Even when `"hidden"`, Power BI, Tableau, and Power Query expose `tbl_Verified_KPIs` in their top-level table navigator while keeping strictly 5 visible tabs for traditional PMs.

### A.3 Cross-Sheet Formula Evaluator & Gate 2 Audit Updates

Update [audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py) and [test_excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/tests/test_excel_writer.py):

1. **Cross-Sheet Reference Resolution in `ExcelSheetEvaluator` ([audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L280-L434)):**
   - Add `CROSS_SHEET_REF_RE = re.compile(r"^(?:'([^']+)'|([A-Za-z0-9_]+))!\$?([A-Z]{1,3})\$?(\d+)$")`.
   - Accept optional `workbook: Workbook | None = None` and shared `_peer_evaluators: dict[str, ExcelSheetEvaluator]` so `eval_expr("'Cash Flow'!H26")` delegates to the `'Cash Flow'` evaluator with global `(sheet_name, coord)` cycle detection (`#REF!` on circular refs or missing sheet names).
2. **Dedicated `_audit_bi_fact_feed_sheet` in [audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py#L1632-L1657):**
   - Exempt `BI_Fact_Feed` from the presentation-only blue-literal font check (`sheet_name not in ("Notes", "BI_Fact_Feed")`) and skip `BI_Fact_Feed` in `_audit_cross_tab_metric_consistency` / `_ticker_text_corpus` so normalized pointers do not trigger duplicate-presentation warnings.
   - Verify `tbl_Verified_KPIs` exists in `ws.tables`, headers match the exact 14-column contract, `(ticker, period_scope, metric_id)` keys are 100% unique, every `value_millions` cell starts with `=` and evaluates without `#REF!`/`#VALUE!`/`#DIV/0!`, `audit_state` is in `{"PASS", "DERIVED", "EXPLAINED", "FAIL"}`, and `bbox_coords` parses into 4 normalized floats within `[0.0, 1.05]`.
3. **Sheet Constants in [excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py#L28) & [test_excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/tests/test_excel_writer.py#L243-L256):**
   - Split `PRESENTATION_SHEETS = ("Financials", "Segments", "Cash Flow", "Guidance", "Notes")`, `BI_FEED_SHEET = "BI_Fact_Feed"`, and `REQUIRED_SHEETS = (*PRESENTATION_SHEETS, BI_FEED_SHEET)`.

---

## Option B: FastAPI + DuckDB "Verified BI & Visual Tooltip Shim" (`src/dashboard_shim.py`)

### B.1 DuckDB In-Memory + Parquet Auto-Materialization Engine (`DashboardStore`)

Create `src/dashboard_shim.py` backed by `duckdb`, `fastapi`, `openpyxl`, and `pymupdf` (`fitz`):

1. **Zero-Stale Workbook Ingestion (`sync_if_needed()`):**
   - Watches `(master_xlsx_path.stat().st_mtime_ns, validation_json_path.stat().st_mtime_ns)` under a thread-safe `threading.RLock`.
   - Loads `LP_Portfolio_Comp_Master.xlsx` (`data_only=False`), evaluates every cross-sheet formula on `BI_Fact_Feed` using `ExcelSheetEvaluator` (reflecting any analyst edits saved in Excel immediately, even without cached `<v>` tags), and cross-checks `out/validation_report.json`.
   - **Defense-in-Depth Quarantine Promotion:** If `out/validation_report.json` contains any `ValidationResult` with `status == "FAIL"` for `(ticker, check_id)` associated with a row—or if `audit_state == "FAIL"` in the workbook—the row is forced to `effective_audit_state = "FAIL"` and `is_quarantined = TRUE`.
   - **Numeric Type Safety:** Separates formula outputs into `value_millions: DOUBLE | NULL`, `yoy_pct: DOUBLE | NULL`, and `yoy_status: VARCHAR` (`"NUMERIC"`, `"Loss-to-Profit"`, `"Profit-to-Loss"`, or `"N/A"`), plus precomputed `citation_crop_url: VARCHAR | NULL`.
2. **DuckDB Schema & Atomic Parquet Export:**
   - Populates DuckDB table `kpis_all` and defines the approval-gated SQL view `v_verified_kpis`:
     ```sql
     CREATE OR REPLACE VIEW v_verified_kpis AS
     SELECT
         ticker, period_end, fiscal_label, period_scope, statement_tab,
         metric_id, value_millions, unit, yoy_pct, yoy_status,
         audit_state, numerical_confidence, source_page, bbox_coords,
         signoff_status, citation_crop_url
     FROM kpis_all
     WHERE effective_audit_state IN ('PASS', 'DERIVED', 'EXPLAINED')
       AND COALESCE(signoff_status, 'PENDING_REVIEW') NOT IN ('REJECTED', 'QUARANTINED')
       AND value_millions IS NOT NULL;
     ```
   - Automatically materializes `out/lp_verified_kpis.parquet` via atomic temp-file `.replace()` using DuckDB's native Parquet writer (`COPY (SELECT * FROM v_verified_kpis) TO '...' (FORMAT PARQUET, COMPRESSION ZSTD)`) both at pipeline completion ([pipeline.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/pipeline.py#L170-L178)) and on every workbook reload in `dashboard_shim.py`.

### B.2 Endpoint Specifications

| Method & Route | Query / Body Parameters | Behavior & Response Contract |
|---|---|---|
| `GET /api/v1/kpis` | `format=json\|csv\|parquet`, `ticker`, `period_scope`, `statement_tab`, `require_signoff: bool = False` | Queries `v_verified_kpis` (parameterized DuckDB SQL). Never returns `audit_state == "FAIL"` or `REJECTED` rows. When `require_signoff=true`, additionally enforces `signoff_status = 'APPROVED'`. Streams JSON array, RFC-4180 CSV (`text/csv`), or ZSTD Parquet (`application/vnd.apache.parquet`). |
| `GET /api/v1/quarantine` | `ticker` (optional) | Returns all held-back rows (`effective_audit_state = 'FAIL'` or `signoff_status IN ('REJECTED', 'QUARANTINED')`) with quarantine reason so data engineering / audit teams can inspect blocked exceptions. |
| `GET /api/v1/citation-crop/{ticker}/{metric_id}.png` | `period_scope` (optional), `scale: float = 2.0` (`1.0..4.0`), `mode: Literal["row", "cell"] = "row"` | Renders a crisp `2x` Retina PNG of the exact cited table row / footnote + colored bounding box from `out/{TICKER}_Audited.pdf` with `ETag` & `Cache-Control` headers (`<15ms` cached hover latency). |
| `POST /api/v1/webhooks/workbook-approved` | JSON body `{workbook_path?, ticker?, approved_by, metric_ids?, cell_overrides?}` + optional `X-Reducto-Signature` HMAC | Phase 2 enterprise approval webhook: applies optional `@reductoai/xlsx-editor` approval metadata, updates `signoff_status -> "APPROVED"`, appends to `out/approval_audit_log.jsonl`, refreshes DuckDB + `out/lp_verified_kpis.parquet`, and returns refresh summary. |
| `GET /api/v1/health` | — | Returns workbook SHA-256, last sync timestamp, `verified_kpi_count`, `quarantined_kpi_count`, and `parquet_path`. |

### B.3 Dynamic Visual Provenance Crop Geometry (`render_citation_crop_png`)

To ensure BI hover tooltips show human-readable context rather than an isolated digit box, `render_citation_crop_png()` implements smart full-row framing following [reducto-v3-sdk](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/.agents/skills/reducto-v3-sdk/SKILL.md#L32-L40):

1. Open `out/{TICKER}_Audited.pdf` (which already contains the subtle role-colored annotations from [annotate_pdf.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/annotate_pdf.py#L91-L159); fall back to raw source PDF if absent) and index `page = doc[source_page - 1]`.
2. Convert normalized `bbox_coords` `(left, top, width, height)` using `W, H = page.rect.width, page.rect.height`:
   - Target box: `target_rect = fitz.Rect(left * W, top * H, (left + width) * W, (top + height) * H)`.
   - Full-row / footnote viewport (`mode="row"`):
     - Horizontal span: `clip_x0 = max(0.0, min(0.04 * W, target_rect.x0 - 16.0))` to `clip_x1 = min(W, max(0.96 * W, target_rect.x1 + 16.0))` — capturing the left-hand line-item label, all comparative columns, or the full Note 4 paragraph width.
     - Vertical span: `clip_y0 = max(0.0, target_rect.y0 - max(22.0, 0.028 * H))` to `clip_y1 = min(H, target_rect.y1 + max(26.0, 0.035 * H))`.
3. Draw a crisp `1.8pt` spotlight border around `target_rect` (Emerald `#16A34A` for `PASS`, Amber `#D97706` for `EXPLAINED`, Royal Blue `#2563EB` for `DERIVED`) on an in-memory temporary single-page document copy (so on-disk `{TICKER}_Audited.pdf` is never mutated), then rasterize with `fitz.Matrix(scale, scale)` (`2.0x` = 144 DPI Retina PNG) and memoize in an `lru_cache(maxsize=256)` keyed by `(pdf_mtime_ns, source_page, bbox_coords, scale, mode)`.
4. **Flagship Demo Verification:** Requesting `GET /api/v1/citation-crop/AAPL/unrestricted_liquidity.png` crops page 11 of `AAPL_Audited.pdf` directly across Note 4 Footnote `(2)` (*"...total marketable securities included \$14.1 billion and \$13.8 billion, respectively, that were restricted from general use, related to the State Aid Decision..."*) with its amber variance highlight box.

### B.4 Phase 2 Enterprise Upgrade Blueprint (`@reductoai/xlsx` & `@reductoai/xlsx-editor`)

```mermaid
sequenceDiagram
    participant Reducto as "Reducto V3 Extract + Gate 1"
    participant OfficeSDK as "@reductoai/xlsx/node (Headless Engine)"
    participant Editor as "@reductoai/xlsx-editor (React Review UI)"
    participant Shim as "FastAPI + DuckDB Shim"
    participant BI as "Power BI / Tableau / Snowflake"

    Reducto->>OfficeSDK: Cited JSON bundle + 24-check GAAP status
    OfficeSDK->>OfficeSDK: ExcelWorkbook.open("PM_15Tab_Historical.xlsx")
    OfficeSDK->>OfficeSDK: Lossless cell writeback + headless formula recalc across 15 tabs
    OfficeSDK->>Editor: Stream recalculated .xlsx + linked PDF bbox coordinates
    Editor->>Editor: Analyst 5-min review & optional cell override
    Editor->>Shim: Click "Approve" -> POST /api/v1/webhooks/workbook-approved
    Shim->>Shim: Verify HMAC, set signoff_status=APPROVED, rebuild DuckDB & Parquet
    Shim-->>BI: Trigger dataset refresh + live /citation-crop/*.png tooltips
```

Add `integrations/reducto_xlsx_sync/` containing:
1. **`sync_bespoke_model.ts`:** Reference TypeScript adapter using Reducto's Office SDK (`import { ExcelWorkbook } from "@reductoai/xlsx/node"`) demonstrating how Phase 2 mutates an LP's existing 15-tab historical `.xlsx` model in place (`sheet.getRange(...).values` / `.formulas`), invokes Reducto's built-in headless formula recalculation engine across dependent tabs without desktop Excel/LibreOffice, performs a lossless save preserving untouched sheets/charts, and posts the signed approval webhook to `http://localhost:8000/api/v1/webhooks/workbook-approved`.
2. **`README.md`:** Concise Phase 2 deployment guide covering `npm.reducto.ai` registry configuration, `@reductoai/xlsx-editor` React embedding, HMAC webhook signing (`REDUCTO_WEBHOOK_SECRET`), and Power BI / Tableau Image-URL tooltip binding instructions.

---

## Option C: Read-Only Model Context Protocol (MCP) Wrapper (`src/mcp_verified_kpis.py`)

Build a compact, strictly read-only MCP server (`~55` lines including docstrings and type hints) using `mcp.server.fastmcp.FastMCP` that imports `DashboardStore` and `render_citation_crop_png` directly from `src/dashboard_shim.py` (zero duplicated logic):

1. **Read-Only MCP Tools:**
   - **`query_verified_kpis(ticker: str | None = None, period_scope: str | None = None, metric_search: str | None = None, require_signoff: bool = False) -> list[dict[str, Any]]`**
     Queries `v_verified_kpis` via parameterized SQL. Quarantined (`audit_state == "FAIL"` or `REJECTED`) rows are structurally unreachable. Returns `value_millions`, `unit`, `yoy_pct`, `yoy_status`, `audit_state`, `numerical_confidence`, `source_page`, `bbox_coords`, and `signoff_status`.
   - **`query_verified_sql(sql: str) -> list[dict[str, Any]]`**
     Opens an ephemeral **read-only DuckDB connection mounted exclusively over `out/lp_verified_kpis.parquet`** (`CREATE VIEW verified_kpis AS SELECT * FROM read_parquet(...)`) and rejects any statement not starting with `SELECT` or `WITH` (plus DuckDB `access_mode='READ_ONLY'` / disabled external file access). Because `lp_verified_kpis.parquet` already excludes `FAIL` rows, an LLM agent can run cross-portfolio ratios and rankings with **zero possibility** of reading unverified numbers or mutating state.
   - **`get_citation_crop(ticker: str, metric_id: str, period_scope: str | None = None) -> Image`**
     Calls `render_citation_crop_png()` and returns `mcp.server.fastmcp.Image(data=png_bytes, format="png")` so Claude Desktop, ChatGPT Enterprise, Copilot, and Antigravity render the cropped 2x Retina PDF proof inline alongside every cited answer.
2. **Transports:** Supports default `stdio` (`uv run python -m src.mcp_verified_kpis`) for desktop/IDE clients and `--transport streamable-http --port 8001` for enterprise agent gateways.

---

## Dependencies, File Changes & Implementation Sequence

### 1. Dependency Additions ([pyproject.toml](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/pyproject.toml))
- **Runtime `dependencies`:** `duckdb>=1.1.0`, `fastapi>=0.115.0`, `uvicorn>=0.30.0`, `mcp>=1.2.0`
- **Dev `dependency-groups.dev`:** `httpx>=0.27.0` (required by `fastapi.testclient.TestClient` for 100% offline endpoint tests)

### 2. Planned File Touch Map

| File | Action | Summary of Changes |
|---|---|---|
| [pyproject.toml](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/pyproject.toml) | Modify | Add `duckdb`, `fastapi`, `uvicorn`, `mcp` (runtime) and `httpx` (dev). |
| [src/config.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/config.py) | Modify | Add `bi_feed_visibility` (`visible` \| `hidden`, default `visible`) and `parquet_path` (`out/lp_verified_kpis.parquet`). |
| [src/excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py) | Modify | Add `FactFeedAnchor` capture across `Financials`, `Segments`, `Cash Flow`, and `Guidance`; add `_populate_bi_fact_feed_sheet` with `tbl_Verified_KPIs` `ListObject`, live cross-sheet `=` formulas, footnote bbox union on reconciled metrics, and `signoff_status` `DataValidation`. |
| [src/audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py) | Modify | Extend `ExcelSheetEvaluator` with cross-sheet `Sheet!Cell` / `'Sheet Name'!Cell` evaluation; add `_audit_bi_fact_feed_sheet`; scope presentation-only color/cross-tab checks to `PRESENTATION_SHEETS`. |
| `src/dashboard_shim.py` | Create | FastAPI + DuckDB service: workbook formula sync, `mtime` auto-reload, `out/lp_verified_kpis.parquet` export, `GET /api/v1/kpis`, `GET /api/v1/quarantine`, `GET /api/v1/citation-crop/{ticker}/{metric_id}.png`, `POST /api/v1/webhooks/workbook-approved`, and `GET /api/v1/health`. |
| `src/mcp_verified_kpis.py` | Create | Read-only `FastMCP` server exposing `query_verified_kpis`, `query_verified_sql`, and `get_citation_crop`. |
| [src/pipeline.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/pipeline.py) | Modify | Auto-export `out/lp_verified_kpis.parquet` from `LP_Portfolio_Comp_Master.xlsx` + `validation_report.json` during pipeline runs so Parquet is immediately ready in `out/`. |
| `integrations/reducto_xlsx_sync/` | Create | `sync_bespoke_model.ts` + `README.md` reference integration for Phase 2 `@reductoai/xlsx` headless mutation & `@reductoai/xlsx-editor` approval webhooks. |
| [Makefile](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/Makefile) & [README.md](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/README.md) | Modify | Add `serve-bi` (`uvicorn src.dashboard_shim:app`) and `serve-mcp` targets; document Power BI / Tableau / Snowflake / MCP integration workflows. |
| [tests/test_excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/tests/test_excel_writer.py) | Modify | Update sheet assertions for `PRESENTATION_SHEETS` + `BI_Fact_Feed` (`tbl_Verified_KPIs`, cross-sheet live formulas, hidden-mode option). |
| `tests/test_dashboard_and_mcp.py` | Create | Offline end-to-end tests covering formula mutation propagation, `audit_state == "FAIL"` quarantine, Parquet schema/types, 2x Retina PNG crop dimensions/magic bytes on `AAPL/unrestricted_liquidity`, webhook approval flow, and MCP tool calls. |

### 3. Ordered Execution Phases

1. **Phase 1 — Dependencies & Cross-Sheet Formula Evaluator:** Update `pyproject.toml`, run `uv sync`, and upgrade `ExcelSheetEvaluator` in [src/audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py) with unit tests for intra-sheet and cross-sheet (`Financials!E8`, `'Cash Flow'!H26`) evaluation and cycle detection.
2. **Phase 2 — Option A (`BI_Fact_Feed` & `tbl_Verified_KPIs` + Gate 2 Validator):** Instrument `FactFeedAnchor` collection in [src/excel_writer.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/excel_writer.py), build `_populate_bi_fact_feed_sheet`, wire `_audit_bi_fact_feed_sheet` in [src/audit_framework.py](file:///Users/eric/Development/code/ReductoAI/earnings_process_interview/src/audit_framework.py), regenerate `out/*.xlsx` via `uv run python -m src.pipeline --offline-fixtures`, and verify `0` open audit errors.
3. **Phase 3 — Option B (`src/dashboard_shim.py` + Auto-Parquet + Phase 2 `@reductoai/xlsx` Reference):** Implement `DashboardStore`, DuckDB `v_verified_kpis`, Parquet auto-export in `pipeline.py` and `dashboard_shim.py`, `render_citation_crop_png`, all FastAPI routes, and `integrations/reducto_xlsx_sync/`.
4. **Phase 4 — Option C (`src/mcp_verified_kpis.py`):** Implement the read-only `FastMCP` wrapper over `DashboardStore` and `render_citation_crop_png`.
5. **Phase 5 — Full Offline Test, Lint & Audit Verification:**
   - Run `uv run python -m src.pipeline --offline-fixtures`
   - Run `uv run python .agents/skills/earnings-workbook-auditor/scripts/run_audit.py --offline-fixtures` (`Open Errors = 0`, `Accounting FAIL = 0`)
   - Run `REDUCTO_API_KEY="" uv run pytest -q` and `make lint` (`ruff check`).

---

## Key Verification Scenarios (`tests/test_dashboard_and_mcp.py`)

1. **Live Excel Edit → BI Propagation Test:** Mutate an extracted blue input cell on `Financials` (e.g., revising a number by `+$100M`) and save `.xlsx` *without* opening desktop Excel; assert `GET /api/v1/kpis` and `out/lp_verified_kpis.parquet` automatically reflect the updated formula-evaluated number on both the P&L line and dependent margin/subtotal KPIs.
2. **Hard `FAIL` Quarantine Test:** Inject `audit_state = "FAIL"` on one `BI_Fact_Feed` row and a `status = "FAIL"` check in `validation_report.json` on another; assert neither metric appears in `GET /api/v1/kpis` (`json`, `csv`, `parquet`), `out/lp_verified_kpis.parquet`, or MCP `query_verified_kpis` / `query_verified_sql`, while both appear with reasons in `GET /api/v1/quarantine`.
3. **Apple `$138.9B` Unrestricted Liquidity Visual Tooltip Test:** Request `GET /api/v1/citation-crop/AAPL/unrestricted_liquidity.png`; assert HTTP `200`, `image/png` signature (`\x89PNG\r\n\x1a\n`), 2x Retina pixel dimensions (`width > 900px`), `ETag` cache hit (`304` or cached bytes), and identical `Image` payload via MCP `get_citation_crop("AAPL", "unrestricted_liquidity")`.
4. **SQL-Injection / Read-Only MCP Sandbox Test:** Assert `query_verified_sql("DROP VIEW verified_kpis")` and `query_verified_sql("COPY ... TO ...")` are rejected cleanly while `SELECT ticker, metric_id, value_millions FROM verified_kpis WHERE ticker = 'AMZN'` returns verified records.
