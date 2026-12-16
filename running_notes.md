# Session Notes

- **Decimal Identity:** A mandatory accounting equality check (e.g., `Assets == Liabilities + Equity` or `sum(segment sales) == consolidated revenue`) evaluated with Python's exact base-10 `Decimal` type (avoiding binary floating-point rounding drift). Both sides must match exactly; any mismatch flags an extraction error.

## High-Level Categories of Deterministic Checks (Accuracy & Anti-Hallucination)

1. **Source-Page Verification:** Confirms extracted numbers actually appear in the text of the cited PDF page.
2. **Math & Accounting Cross-Checks:** Verifies that numbers pulled from different tables add up to the same totals (e.g., business-unit sales match total sales, expenses and profits reconcile, assets equal liabilities plus equity, cash flow math holds).
3. **Footnote & Exception Bridges:** Reconciles expected differences between tables (like restricted cash, corporate overhead, or headline rounding) against the company's footnotes.
4. **Missing-Data Guards:** Ensures figures not disclosed in a filing stay blank rather than being guessed, divided, or filled with zeros.
5. **Workbook Formula & Sign Checks:** Verifies spreadsheet formulas calculate accurately and handle negative-to-positive swings safely.
6. **Automatic Quarantine Gate:** Blocks publishing and isolates the output if any check fails, so unverified numbers don't reach downstream reports.

## Why Extraction Uses Two Passes
- **Pass 1** extracts filing metadata, core financial statements, and forward guidance; **Pass 2** extracts business segments, product categories, cash flows, and balance sheet/liquidity.
- **Why not one pass?** One giant schema lowers accuracy, risks output truncation/dropped citations, and overloads prompts. Two focused passes use tailored rules on the same cached PDF parse (`jobid://`), improving reliability without paying to parse twice.

## Pipeline Architecture (Business View)

```mermaid
flowchart TD
    A["Raw PDF Filings"] --> B["Document Classification"]
    B --> C["Layout Parsing & Caching (Read Once)"]
    C --> D["Pass 1: Core Financials & Guidance"]
    C --> E["Pass 2: Segments, Cash Flow & Footnotes"]
    D --> F["Data Standardization & Source Citation Tagging"]
    E --> F
    F --> G["Accounting Verification & Math Cross-Checks"]
    G --> H["Visual Audit PDFs (Color-Coded Highlights)"]
    G --> I["Formatted Excel Workbooks & Master Comp"]

    style C fill:#e1f5fe,stroke:#01579b
    style G fill:#fff9c4,stroke:#fbc02d
```

## Explained Variances & Bridges (All 6 Across Both Companies)
- **What a "bridge" is:** A reconciliation connecting two legitimately different reported figures by showing the specific adjustment, footnote, or GAAP rule that explains the gap.
- **Why this matters:** Naive document pipelines either force-match numbers (hallucinating), miss the gap entirely, or throw false errors on real-world GAAP reporting differences.

### Amazon (`AMZN`) — 2 Explained Variances
1. **Restricted Cash Bridge (`AMZN_CASH_RESTRICTED_BRIDGE`):** Cash Flow Statement ending cash (p. 5: `$82,312M`, which includes restricted cash under GAAP ASC 230) exceeds Balance Sheet unrestricted cash (p. 9: `$78,779M`) by **`$3,533M`** of implied restricted cash (no separate footnote in the earnings release).
2. **Headline Rounding (`AMZN_HEADLINE_ROUNDING`):** Page 1 headline prose (`$187.8B` = `$187,800M`) differs from the exact Income Statement net sales (`$187,792M`) by **`$8M`** due to 1-decimal billion rounding; the exact statement figure is used.

### Apple (`AAPL`) — 4 Explained Variances
3. **Q3 Segment Operating Income Bridge (`AAPL_SEG_OPINC_BRIDGE_Q3`):** Geographic segments sum to `$35,095M` vs. consolidated operating income of `$25,352M`; reconciled in Note 11 (p. 15) by unallocated corporate deductions (`-$8,006M` R&D and `-$1,737M` other corporate expenses = **`-$9,743M`**).
4. **9M Segment Operating Income Bridge (`AAPL_SEG_OPINC_BRIDGE_9M`):** Nine-month segments sum to `$122,889M` vs. consolidated `$93,625M`; reconciled in Note 11 by `-$23,605M` R&D and `-$5,659M` other corporate expenses = **`-$29,264M`**.
5. **Restricted Cash Bridge (`AAPL_CASH_RESTRICTED_BRIDGE`):** Cash Flow Statement ending cash (`$26,635M`) exceeds Balance Sheet unrestricted cash (`$25,565M`) by **`$1,070M`** of restricted cash per GAAP ASC 230.
6. **Restricted Marketable Securities / Escrow (`AAPL_LIQUIDITY_RESTRICTED_SECURITIES`):** Gross cash + marketable securities (`$153,041M`) includes **`$14,100M`** held in EU State Aid escrow (Note 4 fn 2 / Note 6), yielding **`~$138,941M`** in true unrestricted liquidity.

## 4-Way Benchmark Summary (41 Total Pages, 24-Check Baseline)
- **Tier 0 — Basic PDF Text Extraction (`PyMuPDF`):**
  - *What it gives you:* Raw text pulled straight out of the PDF in **0.11 seconds total** for `$0`.
  - *Results:* Passed only **4/24** checks (failed 20). Breaks on multi-column tables, reversed year columns, and cross-page footnotes.
  - *When to pick it:* Never for financial reporting—only useful as a baseline to prove why simple text scraping fails.
- **Tier 1 — Lightweight AI Parser (`r-1-mini` + Standard Extract):**
  - *What it gives you:* Smaller, lighter AI layout reader + structured data extraction.
  - *Results:* **24/24 passed** | `87.39s` | `177.10` credits (`$0.43`/filing avg).
  - *When to pick it:* High-volume, simpler documents where you want to minimize parse credits.
- **Tier 2 — Flagship AI Parser (`r-1` + Standard Extract) *(Production Default)*:**
  - *What it gives you:* Full-strength AI layout reader built for dense financial tables and footnotes + structured extraction.
  - *Results:* **24/24 passed** | `86.26s` | `214.00` credits (`$0.41`/filing avg).
  - *When to pick it:* **Best overall choice for production**—highest table/footnote resilience at the same speed and essentially the same cost as Tier 1.
- **Tier 3 — Flagship AI Parser + Deep Agentic Extract (`r-1` + `deep_extract=True`):**
  - *What it gives you:* Extra multi-step AI double-checking on dense pages.
  - *Results:* **24/24 passed** | `166.60s` | `24.00` credits (run on only the **6 densest pages**—NOT all 41; full-document list cost is **2x higher** at `$0.82`/filing).
  - *When to pick it:* Only as a targeted fallback for unusually messy pages where Tier 2 fails a check—overkill as a default (2x cost and ~2x latency for zero extra accuracy here).

## Why Output Filenames Could Change (and Code Fix)
- **Cause:** `_workbook_filename_for_bundle()` in `src/pipeline.py` previously only matched literal `Q1`/`Q2`/`Q3`/`Q4` tokens in the extracted period label. When a live API run returned `"Fourth Quarter 2024"` instead of `"Q4 2024"`, it fell back to `AMZN_Earnings.xlsx` instead of `AMZN_Q4_2024.xlsx`.
- **Fix applied:** Normalized spelled-out ordinals (`FIRST/SECOND/THIRD/FOURTH QUARTER`, `1ST–4TH QUARTER`) to `Q1–Q4` (with fallback year from `period_end_date`) in `src/pipeline.py`, guaranteeing deterministic filenames across live runs.

## `BI_Fact_Feed` Audit States (`PASS` / `DERIVED` / `EXPLAINED`)
- **`PASS`:** Extracted literal backed by passing accounting checks.
- **`DERIVED`:** Computed via Excel formula (e.g., FCF, margins).
- **`EXPLAINED`:** KPI tied to an `EXPLAINED_VARIANCE` check (reconciled footnote/GAAP bridge).
- **Row count vs. check count:** Multiple KPI rows can map to one check (e.g., all 5 Apple segment rows map to Note 11), so `BI_Fact_Feed` `EXPLAINED` rows > the 6 `Notes`-tab checks.

## Confidence Scores
- **Source:** Computed directly by Reducto V3 API (`granular_confidence.extract_confidence`, enabled via `numerical_confidence=True`) from internal parse + extraction probabilities.
- **Role:** Triage signal for standalone cells (`49/523` scored cells `< 96%`, median `99.1%–99.3%`); exact accounting math overrides confidence on tied-out numbers.
