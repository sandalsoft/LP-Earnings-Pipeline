.PHONY: sync run audit audit-fix benchmark test lint clean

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

test:
	REDUCTO_API_KEY="" uv run pytest

lint:
	uv run ruff check schemas src tests .agents/skills/earnings-workbook-auditor/scripts

clean:
	rm -rf out/*.xlsx out/*.pdf out/quarantine out/validation_report.json out/bundle_audit_report.json out/workbook_audit_report.json out/unified_audit_report.json out/benchmark_results.md
