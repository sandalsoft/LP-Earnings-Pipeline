#!/usr/bin/env python3
"""Unified CLI runner for the `earnings-workbook-auditor` skill.

Executes all three validation & verification stages in a single pass:
  1. Four-state `Decimal` accounting reconciliations (`src.validate.validate_bundle`).
  2. Pre-render JSON bundle provenance, domain bounds, sign, period, and text audit (`audit_and_fix_bundle`).
  3. Post-render `.xlsx` formula evaluation, bounds, logic, cross-tab, and source-PDF audit (`audit_workbook`).
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

# Ensure repo root is importable regardless of current working directory or `.agent` vs `.agents` root
REPO_ROOT = next(
    (p for p in Path(__file__).resolve().parents if (p / "pyproject.toml").is_file()),
    Path(__file__).resolve().parents[4],
)
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from rich.console import Console  # noqa: E402
from rich.table import Table  # noqa: E402

from schemas import DocumentExtractionBundle  # noqa: E402
from src.audit_framework import (  # noqa: E402
    AuditIssue,
    WorkbookAuditReport,
    audit_and_fix_bundle,
    audit_workbook,
)
from src.validate import BundleValidationReport, validate_bundle  # noqa: E402

console = Console()


def _discover_bundles(explicit_paths: list[Path], *, offline_fixtures: bool) -> list[Path]:
    if explicit_paths:
        return [p for p in explicit_paths if p.is_file()]
    if offline_fixtures:
        return sorted((REPO_ROOT / "tests" / "fixtures").glob("*_extracted.json"))
    cache_dir = REPO_ROOT / ".cache" / "bundles"
    if cache_dir.is_dir():
        cached = sorted(cache_dir.glob("*.json"))
        if cached:
            return cached
    return []


def _discover_workbooks(explicit_paths: list[Path]) -> list[Path]:
    if explicit_paths:
        return [p for p in explicit_paths if p.is_file() and not p.name.startswith("~$")]
    out_dir = REPO_ROOT / "out"
    if not out_dir.is_dir():
        return []
    return sorted(p for p in out_dir.glob("*.xlsx") if not p.name.startswith("~$"))


def _render_accounting_summary(val_reports: list[BundleValidationReport]) -> int:
    if not val_reports:
        return 0
    tbl = Table(title="Stage 1 — Four-State Decimal Accounting Reconciliations")
    tbl.add_column("Ticker", style="bold")
    tbl.add_column("Period")
    tbl.add_column("PASS", justify="right", style="green")
    tbl.add_column("DERIVED", justify="right", style="cyan")
    tbl.add_column("EXPLAINED_VARIANCE", justify="right", style="yellow")
    tbl.add_column("FAIL", justify="right", style="red")

    total_fails = 0
    for rep in val_reports:
        counts = rep.counts_by_status()
        total_fails += counts["FAIL"]
        tbl.add_row(
            rep.ticker,
            rep.period_label,
            str(counts["PASS"]),
            str(counts["DERIVED"]),
            str(counts["EXPLAINED_VARIANCE"]),
            str(counts["FAIL"]),
        )
    console.print(tbl)

    for rep in val_reports:
        for chk in rep.checks:
            if chk.status == "FAIL":
                console.print(
                    f"  [bold red]FAIL[/bold red] {rep.ticker} [{chk.check_id}] "
                    f"{chk.formula_description}: LHS={chk.lhs_value} vs RHS={chk.rhs_value} ({chk.explanation})"
                )
    return total_fails


def _render_issues_table(title: str, rows: list[tuple[str, AuditIssue]]) -> tuple[int, int, int]:
    tbl = Table(title=title)
    tbl.add_column("Artifact", style="bold")
    tbl.add_column("Rule ID", style="cyan")
    tbl.add_column("Brief Rule", justify="center")
    tbl.add_column("Severity")
    tbl.add_column("Location")
    tbl.add_column("Status")
    tbl.add_column("Finding")

    open_errors = 0
    open_warnings = 0
    fixed = 0

    if not rows:
        tbl.add_row("ALL", "ALL_RULES", "1–4", "[green]PASS[/green]", "All Scope", "[green]CLEAN[/green]", "0 issues")
    for artifact_name, iss in rows:
        sev_str = f"[red]{iss.severity}[/red]" if iss.severity == "ERROR" else f"[yellow]{iss.severity}[/yellow]"
        if iss.auto_fixed:
            status_str = "[bold green]FIXED[/bold green]"
            fixed += 1
        else:
            status_str = "[bold red]OPEN[/bold red]" if iss.severity == "ERROR" else "[yellow]OPEN[/yellow]"
            if iss.severity == "ERROR":
                open_errors += 1
            else:
                open_warnings += 1
        tbl.add_row(
            artifact_name,
            iss.rule_id,
            f"Rule {iss.brief_rule}",
            sev_str,
            iss.location,
            status_str,
            iss.message,
        )

    console.print(tbl)
    return open_errors, open_warnings, fixed


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Run accounting tie-outs, bounds checks, formula/logic checks, and source-PDF audits."
    )
    parser.add_argument(
        "--xlsx",
        nargs="*",
        type=Path,
        default=[],
        help="Workbook `.xlsx` paths to audit (defaults to `out/*.xlsx`, excluding `~$` lockfiles).",
    )
    parser.add_argument(
        "--bundles",
        nargs="*",
        type=Path,
        default=[],
        help="Extraction bundle `.json` paths to validate (defaults to `.cache/bundles/*.json` if present).",
    )
    parser.add_argument(
        "--offline-fixtures",
        action="store_true",
        help="Audit `tests/fixtures/*_extracted.json` when `--bundles` is not specified.",
    )
    parser.add_argument(
        "--source-dir",
        type=Path,
        default=REPO_ROOT,
        help="Directory containing issuer source PDFs (defaults to repository root).",
    )
    parser.add_argument(
        "--no-source",
        action="store_true",
        help="Skip source-PDF checks (citation-page verification and disclosed-but-omitted scans).",
    )
    parser.add_argument(
        "--fix",
        action="store_true",
        help="Repair auto-fixable `.xlsx` formula, sign, midpoint, empty-SUM, and boilerplate defects in-place.",
    )
    parser.add_argument(
        "--fix-bundles",
        action="store_true",
        help="Repair auto-fixable JSON bundle defects and write updated JSON back to `--bundles` paths.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Exit with code 1 if any open WARNING remains (default fails on accounting FAIL or open ERROR).",
    )
    parser.add_argument(
        "--report-json",
        type=Path,
        default=REPO_ROOT / "out" / "unified_audit_report.json",
        help="Output path for the combined JSON audit report.",
    )
    args = parser.parse_args()

    bundle_paths = _discover_bundles(args.bundles, offline_fixtures=args.offline_fixtures)
    xlsx_paths = _discover_workbooks(args.xlsx)

    if not bundle_paths and not xlsx_paths:
        console.print("[yellow]No bundles or `.xlsx` workbooks found to audit.[/yellow]")
        raise SystemExit(1)

    # Stage 1 & Stage 2: Accounting reconciliations + Bundle bounds/provenance/source-PDF audit (Gate 1)
    val_reports: list[BundleValidationReport] = []
    bundle_issue_rows: list[tuple[str, AuditIssue]] = []
    for bp in bundle_paths:
        bundle = DocumentExtractionBundle.model_validate(json.loads(bp.read_text(encoding="utf-8")))
        pdf_cand: Path | None = None
        if not args.no_source and bundle.provenance.source_pdf:
            for d in (args.source_dir, REPO_ROOT, bp.parent):
                if d is not None and (d / bundle.provenance.source_pdf).is_file():
                    pdf_cand = d / bundle.provenance.source_pdf
                    break
        fixed_bundle, b_issues = audit_and_fix_bundle(bundle, fix=args.fix_bundles, pdf_path=pdf_cand)
        for iss in b_issues:
            bundle_issue_rows.append((bp.name, iss))
        if args.fix_bundles and b_issues:
            bp.write_text(json.dumps(fixed_bundle.model_dump(mode="json"), indent=2), encoding="utf-8")
        val_reports.append(validate_bundle(fixed_bundle if args.fix_bundles else bundle))

    acc_fails = _render_accounting_summary(val_reports)
    b_err, b_warn, b_fixed = (0, 0, 0)
    if bundle_paths:
        b_err, b_warn, b_fixed = _render_issues_table(
            "Stage 2 — Extraction Bundle Provenance, Bounds & Rule 1–4 Audit", bundle_issue_rows
        )

    # Stage 3: Rendered `.xlsx` workbook formula, bounds, logic, cross-tab & source-PDF audit
    wb_reports: list[WorkbookAuditReport] = []
    wb_issue_rows: list[tuple[str, AuditIssue]] = []
    for xp in xlsx_paths:
        rep = audit_workbook(
            xp,
            fix=args.fix,
            source_dir=args.source_dir,
            check_source=not args.no_source,
        )
        wb_reports.append(rep)
        for iss in rep.issues:
            wb_issue_rows.append((xp.name, iss))

    w_err, w_warn, w_fixed = (0, 0, 0)
    if xlsx_paths:
        w_err, w_warn, w_fixed = _render_issues_table(
            "Stage 3 — Workbook Formula, Bounds, Logic & Source-PDF Audit", wb_issue_rows
        )

    total_errors = b_err + w_err
    total_warnings = b_warn + w_warn
    total_fixed = b_fixed + w_fixed

    console.print(
        f"[bold]Unified Audit Summary:[/bold] "
        f"Accounting FAIL=[red]{acc_fails}[/red] | "
        f"Open Errors=[red]{total_errors}[/red] | "
        f"Open Warnings=[yellow]{total_warnings}[/yellow] | "
        f"Auto-Fixed=[green]{total_fixed}[/green]"
    )

    payload: dict[str, Any] = {
        "summary": {
            "accounting_fail_count": acc_fails,
            "open_error_count": total_errors,
            "open_warning_count": total_warnings,
            "auto_fixed_count": total_fixed,
        },
        "accounting_reports": [r.model_dump(mode="json") for r in val_reports],
        "bundle_issues": [
            {"bundle": name, **iss.model_dump(mode="json")} for name, iss in bundle_issue_rows
        ],
        "workbook_reports": [r.model_dump(mode="json") for r in wb_reports],
    }
    if args.report_json:
        args.report_json.parent.mkdir(parents=True, exist_ok=True)
        args.report_json.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    if acc_fails > 0 or total_errors > 0 or (args.strict and total_warnings > 0):
        raise SystemExit(1)


if __name__ == "__main__":
    main()
