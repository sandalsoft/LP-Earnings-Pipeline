---
name: reducto-v3-sdk
description: >-
  Enforce Reducto V3 Python SDK conventions: runtime signature introspection,
  parse-once/extract-many via jobid://, mutually exclusive citation/table flags,
  and normalized bounding-box coordinate conversion for PyMuPDF.
---

# reducto-v3-sdk

Guidelines for building reliable, cost-disciplined pipelines on the Reducto V3 Python SDK (PyPI package `reductoai`, imported as `reducto`).

## Non-Negotiable Rules

### 1. SDK Verification First
Always inspect the installed `reducto` Python SDK signatures (`client.upload`, `client.classify.run`, `client.parse.run`, `client.extract.run`) using Python `inspect.signature` before writing wrapper methods so parameter names, Pydantic models, and return types match the exact installed SDK version.

```bash
uv run python -c "import reducto, inspect; c = reducto.Reducto(api_key='test'); print(inspect.signature(c.parse.run)); print(inspect.signature(c.extract.run))"
```

### 2. Parse-Once, Extract-Many (`jobid://`)
1. Upload each PDF once: `upload = client.upload(file=Path(...))`
2. Run `parse` once with explicit `model="r-1"` (or benchmark model tier), store `parse_res.job_id` in `.cache/parse_jobs.json` keyed by `(sha256_of_pdf, model, parse_config_hash)`.
3. Pass `input=f"jobid://{job_id}"` to every `client.extract.run(...)` call.
4. Never use deprecated `/pipeline` endpoints or re-upload/re-parse the same PDF during schema iteration.

### 3. Mutually Exclusive Flags
- **Extract:** Never pass chunking settings when `citations={"enabled": True}` is set in `extract.run`.
- **Parse:** Never combine `return_citations=True` (or block-level citation flags that conflict) with `merge_tables=True` in production Parse runs (except in an isolated negative test case to document any `400` error behavior in `DX_NOTES.md`).

### 4. Normalized Bounding-Box Coordinates
- Reducto bounding boxes `{left, top, width, height}` are normalized ratios in `[0.0, 1.0]` relative to page width `W` and height `H`.
- `bbox.page` is **1-indexed** (`1..N`), whereas PyMuPDF (`fitz.Document`) is **0-indexed** (`doc[page - 1]`).
- Convert accurately via:
  ```python
  page_obj = doc[page - 1]
  W, H = page_obj.rect.width, page_obj.rect.height
  rect = fitz.Rect(left * W, top * H, (left + width) * W, (top + height) * H)
  ```
