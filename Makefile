.PHONY: sync run audit audit-fix benchmark serve-bi serve-mcp serve-mcp-http test lint clean

MCP_TRANSPORT ?= stdio
MCP_PORT ?= 8001

sync:
	uv sync

run:
	uv run python -m src.pipeline

audit:
	uv run python -m src.audit_framework --strict

audit-fix:
	uv run python -m src.audit_framework --fix --strict

benchmark:
	uv run python -m src.benchmark

serve-bi:
	uv run uvicorn src.dashboard_shim:app --host 127.0.0.1 --port 8000 --reload

serve-mcp:
	uv run python -m src.mcp_verified_kpis --transport $(MCP_TRANSPORT) --port $(MCP_PORT)

serve-mcp-http:
	uv run python -m src.mcp_verified_kpis --transport streamable-http --port $(MCP_PORT)

test:
	REDUCTO_API_KEY="" uv run pytest

lint:
	uv run ruff check schemas src tests .agents/skills/earnings-workbook-auditor/scripts

clean:
	rm -rf out/*.xlsx out/*.pdf out/*.parquet out/approval_audit_log.jsonl out/quarantine out/validation_report.json out/bundle_audit_report.json out/workbook_audit_report.json out/unified_audit_report.json out/benchmark_results.md
