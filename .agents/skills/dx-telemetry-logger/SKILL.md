---
name: dx-telemetry-logger
description: >-
  Capture reproducible Reducto SDK, API, and Studio friction during development
  and append structured, evidence-backed product feedback entries to DX_NOTES.md.
---

# dx-telemetry-logger

Turn every real API/SDK friction point encountered during implementation and testing into actionable engineering & product feedback in `DX_NOTES.md`.

## When to Log

Append a structured entry to `DX_NOTES.md` whenever an SDK call, response payload, or document layout exhibits friction, including:
- Parameter naming or nesting inconsistencies across `parse`, `extract`, and `classify`
- Opaque `4xx` / `422` validation errors (e.g., mutually exclusive flags like `merge_tables` + citations, or chunking + `citations.enabled`)
- Missing typed SDK helpers for unwrapping `{value, citations}` leaf wrappers into Pydantic v2 models
- Multi-page table continuations or header propagation (e.g., Apple Form 10-Q Note 4 pp. 10-11)
- Wide multi-period supplemental tables and column header drift risks (e.g., Amazon pp. 10-12 6-quarter + TTM + YoY% tables)
- Missing pre-flight credit/cost estimation endpoints before running `r-1` or `deep_extract` on dense financial tables
- Studio-to-SDK schema export ergonomics and spreadsheet analyst workflows

## Required 4-Part Entry Format

Every entry in `DX_NOTES.md` MUST include:

1. **Title & Category:** One of `End-Customer UX` | `SE POC Velocity` | `SDK/API Ergonomics` (plus Priority / Effort tag: `Quick Win` vs `Strategic Differentiator`)
2. **Reproducible Evidence:** Exact SDK method/endpoint, payload configuration, filing name + PDF page number, and observed response/error
3. **Customer / SE Impact:** Why this slows enterprise financial POCs, increases credit burn, or affects analyst trust
4. **Concrete Product Proposal:** Specific API parameter, SDK helper signature, or Studio UX workflow improvement
