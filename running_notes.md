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
