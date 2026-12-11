# Phase 2 Enterprise Upgrade: `@reductoai/xlsx` Inbound/Outbound Sync

## 1. Why Phase 2 Uses Reducto's Office SDK
Phase 1 (`src/excel_writer.py`) generates clean institutional workbooks with a dual-plane `BI_Fact_Feed` (`tbl_Verified_KPIs`) tab from scratch using `openpyxl`.

In production at an institutional Limited Partner, Portfolio Managers maintain **bespoke 15-tab historical `.xlsx` models** with custom valuation tabs, charts, and conditional formatting that cannot be regenerated from scratch. Upgrading to **Reducto's Office SDK** (`@reductoai/xlsx` + `@reductoai/xlsx-editor`) unlocks:

1. **Lossless In-Place Model Writeback (`@reductoai/xlsx/node`):** Opens existing multi-tab `.xlsx` models, writes verified Reducto-extracted cells into designated input ranges, runs Reducto's built-in headless formula recalculation engine across all tabs (including `BI_Fact_Feed`), and saves without touching historical tabs or formatting.
2. **Browser Human-in-the-Loop Sign-Off (`@reductoai/xlsx-editor`):** Embeds a native Excel grid side-by-side with Reducto bounding-box PDF citations. The moment an analyst clicks **Approve**, `emitApprovalWebhook()` signs and posts `POST /api/v1/webhooks/workbook-approved` to `src/dashboard_shim.py`, flipping `signoff_status -> APPROVED`, atomically refreshing `out/lp_verified_kpis.parquet`, and triggering Power BI / Tableau / Snowflake refresh.

## 2. Registry & Environment Setup
```bash
# Configure Reducto private npm registry with Studio install token
npm config set @reductoai:registry https://npm.reducto.ai/
npm install @reductoai/xlsx @reductoai/xlsx-editor

# Configure shared HMAC secret on the Python BI shim
export REDUCTO_WEBHOOK_SECRET="replace-with-strong-secret"
uv run uvicorn src.dashboard_shim:app --host 127.0.0.1 --port 8000
```

## 3. Power BI / Tableau Hover Tooltip Binding
1. **Power BI (`Get Data -> From Web`):** Connect directly to `http://localhost:8000/api/v1/kpis?format=csv` (or ingest `out/lp_verified_kpis.parquet` via OneLake / Snowflake).
2. Set the `citation_crop_url` column's **Data Category** to **Image URL**.
3. Add a Report Tooltip page containing an Image visual bound to `citation_crop_url`. Hovering over **Apple `$138.9B` Unrestricted Liquidity** (`AAPL` / `unrestricted_liquidity`) renders the 2x Retina crop of **Apple Note 4 p. 11's `$14.1B` State Aid escrow footnote** live inside the executive dashboard.
