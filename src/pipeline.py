"""End-to-end LP Quarterly Earnings Automation Pipeline orchestrator.

Executes:
  Classify -> Parse-Once (`r-1`) -> Cited `jobid://` Extract -> Decimal Accounting Validation
  -> Annotated Visual Audit PDFs -> Institutional Excel Workbooks.
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from rich.console import Console
from rich.table import Table

from schemas import DocumentExtractionBundle
from src.annotate_pdf import generate_annotated_audit_pdf
from src.audit_framework import (
    AuditIssue,
    WorkbookAuditReport,
    audit_and_fix_bundle,
    enforce_bundle_gate,
    publish_validated_workbook,
)
from src.client import ReductoPipelineClient, extract_document_bundle
from src.config import PipelineConfig, load_config
from src.dashboard_shim import DashboardStore
from src.excel_writer import build_issuer_workbook, build_master_comp_workbook
from src.validate import BundleValidationReport, validate_bundle

console = Console()


def _workbook_filename_for_bundle(bundle: DocumentExtractionBundle) -> str:
    tkr = bundle.classification.ticker.upper()
    lbl = bundle.classification.primary_quarter_label.upper()
    ordinal_map = {
        "FIRST QUARTER": "Q1",
        "1ST QUARTER": "Q1",
        "SECOND QUARTER": "Q2",
        "2ND QUARTER": "Q2",
        "THIRD QUARTER": "Q3",
        "3RD QUARTER": "Q3",
        "FOURTH QUARTER": "Q4",
        "4TH QUARTER": "Q4",
    }
    for phrase, short_q in ordinal_map.items():
        if phrase in lbl:
            lbl = lbl.replace(phrase, short_q)
    yr = next((tok for tok in lbl.replace(",", " ").split() if tok.isdigit() and len(tok) == 4), None)
    if yr is None:
        yr = (bundle.classification.period_end_date or "2024")[:4]
    if "FISCAL" in lbl:
        for q in ("Q1", "Q2", "Q3", "Q4"):
            if q in lbl:
                return f"{tkr}_F{q}_{yr}.xlsx"
    for q in ("Q1", "Q2", "Q3", "Q4"):
        if q in lbl:
            return f"{tkr}_{q}_{yr}.xlsx"
    return f"{tkr}_Earnings.xlsx"


def run_pipeline(
    config: PipelineConfig,
    *,
    use_cache: bool = True,
    offline_fixtures: bool = False,
    save_fixtures: bool = True,
    strict: bool = False,
) -> tuple[list[DocumentExtractionBundle], dict[str, BundleValidationReport], list[Path]]:
    """Run the full pipeline across configured portfolio filings and emit all deliverables.

    Enforces two validation gates before writing deliverables to `out/`:
      - Gate 1 (Pre-Render): `audit_and_fix_bundle(..., pdf_path=...)` + `validate_bundle(...)` +
        `enforce_bundle_gate(...)` — blocks PDF/Excel rendering and quarantines bundle on FAIL or open ERROR.
      - Gate 2 (Pre-Publish): builds each `openpyxl.Workbook` in memory, runs full formula/bounds/logic/PDF
        audit, and atomically publishes to `out/*.xlsx` (or diverts to `out/quarantine/` on failure).
    """
    pdf_specs = [
        ("amzn", config.amzn_pdf_path),
        ("aapl", config.aapl_pdf_path),
    ]

    bundles: list[DocumentExtractionBundle] = []
    reports: dict[str, BundleValidationReport] = {}
    bundle_audit_log: dict[str, list[AuditIssue]] = {}
    wb_audit_reports: list[WorkbookAuditReport] = []
    generated_files: list[Path] = []

    client: ReductoPipelineClient | None = None
    if not offline_fixtures:
        client = ReductoPipelineClient(config)

    for slug, pdf_path in pdf_specs:
        fixture_path = config.fixtures_dir / f"{slug}_extracted.json"
        if offline_fixtures:
            raw_json = json.loads(fixture_path.read_text(encoding="utf-8"))
            bundle = DocumentExtractionBundle.model_validate(raw_json)
        else:
            assert client is not None
            bundle = extract_document_bundle(
                client,
                pdf_path,
                parse_model=config.parse_model,
                deep_extract=False,
                use_cache=use_cache,
            )
            if save_fixtures:
                config.fixtures_dir.mkdir(parents=True, exist_ok=True)
                fixture_path.write_text(
                    json.dumps(bundle.model_dump(mode="json"), indent=2),
                    encoding="utf-8",
                )

        # Gate 1: Pre-render bundle + source-PDF validation, citation-page/bbox healing, & accounting tie-out
        bundle, bundle_issues = audit_and_fix_bundle(bundle, fix=True, pdf_path=pdf_path)
        tkr = bundle.classification.ticker.upper()
        report = validate_bundle(bundle)
        enforce_bundle_gate(bundle, bundle_issues, report, out_dir=config.out_dir, strict=strict)

        bundles.append(bundle)
        reports[tkr] = report
        bundle_audit_log[tkr] = bundle_issues

        # 1. Visual Audit PDF (now reflects Gate 1 re-anchored citation pages & bboxes)
        audited_pdf_path = config.out_dir / f"{tkr}_Audited.pdf"
        box_stats = generate_annotated_audit_pdf(pdf_path, bundle, audited_pdf_path)
        generated_files.append(audited_pdf_path)

        # 2. Single-Issuer Institutional Excel Workbook (Gate 2: in-memory audit -> atomic publish or quarantine)
        wb_path = config.out_dir / _workbook_filename_for_bundle(bundle)
        issuer_wb = build_issuer_workbook(bundle, report, bi_feed_visibility=config.bi_feed_visibility)
        wb_rep = publish_validated_workbook(
            issuer_wb,
            wb_path,
            fix=True,
            strict=strict,
            source_dir=pdf_path.parent,
        )
        wb_audit_reports.append(wb_rep)
        generated_files.append(wb_path)

        counts = report.counts_by_status()
        console.print(
            f"[bold green]✓[/bold green] [bold]{tkr}[/bold] ({bundle.classification.primary_quarter_label}) | "
            f"Checks: PASS={counts['PASS']} DERIVED={counts['DERIVED']} "
            f"EXPLAINED={counts['EXPLAINED_VARIANCE']} FAIL={counts['FAIL']} | "
            f"BundleFixes={sum(1 for i in bundle_issues if i.auto_fixed)} | "
            f"PDF Highlights={box_stats['total']} -> [cyan]{wb_path.name}[/cyan]"
        )

    # 3. Master Multi-Issuer Comparable Workbook (Gate 2: in-memory audit -> atomic publish or quarantine)
    master_path = config.out_dir / "LP_Portfolio_Comp_Master.xlsx"
    master_wb = build_master_comp_workbook(bundles, reports, bi_feed_visibility=config.bi_feed_visibility)
    master_rep = publish_validated_workbook(
        master_wb,
        master_path,
        fix=True,
        strict=strict,
        source_dir=config.amzn_pdf_path.parent,
    )
    wb_audit_reports.append(master_rep)
    generated_files.append(master_path)

    # 4. Structured Pre-Render Bundle & Pre-Publish Workbook Audit Reports
    bundle_audit_json_path = config.out_dir / "bundle_audit_report.json"
    bundle_audit_json_path.write_text(
        json.dumps(
            {t: [i.model_dump(mode="json") for i in iss] for t, iss in bundle_audit_log.items()},
            indent=2,
        ),
        encoding="utf-8",
    )
    generated_files.append(bundle_audit_json_path)

    wb_audit_json_path = config.out_dir / "workbook_audit_report.json"
    wb_audit_json_path.write_text(
        json.dumps([r.model_dump(mode="json") for r in wb_audit_reports], indent=2),
        encoding="utf-8",
    )
    generated_files.append(wb_audit_json_path)

    # 5. Structured Accounting Validation Report JSON
    val_json_path = config.out_dir / "validation_report.json"
    val_payload = {
        ticker: rep.model_dump(mode="json") for ticker, rep in reports.items()
    }
    val_json_path.write_text(json.dumps(val_payload, indent=2), encoding="utf-8")
    generated_files.append(val_json_path)

    # 6. Approval-Gated DuckDB -> Parquet Export (`out/lp_verified_kpis.parquet`)
    bi_store = DashboardStore(
        workbook_path=master_path,
        validation_json_path=val_json_path,
        out_dir=config.out_dir,
        parquet_path=config.verified_parquet_path,
    )
    try:
        bi_meta = bi_store.sync_if_needed(force=True)
        generated_files.append(config.verified_parquet_path)
        console.print(
            f"[bold green]✓[/bold green] [bold]BI Parquet Feed[/bold] | "
            f"Verified={bi_meta.verified_count} Quarantined={bi_meta.quarantined_count} -> "
            f"[cyan]{config.verified_parquet_path.name}[/cyan]"
        )
    finally:
        bi_store.close()

    _print_summary_table(bundles, reports, client.credits_used if client else None)
    return bundles, reports, generated_files


def _print_summary_table(
    bundles: list[DocumentExtractionBundle],
    reports: dict[str, BundleValidationReport],
    session_credits: object | None,
) -> None:
    tbl = Table(title="Reducto LP Quarterly Earnings Pipeline — Reconciliation Summary")
    tbl.add_column("Issuer", style="bold")
    tbl.add_column("Filing Type")
    tbl.add_column("Primary Period")
    tbl.add_column("PASS", justify="right", style="green")
    tbl.add_column("DERIVED", justify="right", style="cyan")
    tbl.add_column("EXPLAINED", justify="right", style="yellow")
    tbl.add_column("FAIL", justify="right", style="red")
    tbl.add_column("Parse Job ID")

    for b in bundles:
        tkr = b.classification.ticker.upper()
        c = reports[tkr].counts_by_status()
        tbl.add_row(
            f"{b.classification.company_name} ({tkr})",
            b.classification.document_type,
            b.classification.primary_quarter_label,
            str(c["PASS"]),
            str(c["DERIVED"]),
            str(c["EXPLAINED_VARIANCE"]),
            str(c["FAIL"]),
            b.provenance.parse_job_id,
        )

    console.print(tbl)
    if session_credits is not None:
        console.print(f"[dim]Live session credits consumed this run: {session_credits}[/dim]")


def main() -> None:
    parser = argparse.ArgumentParser(description="Run Reducto LP Quarterly Earnings Pipeline.")
    parser.add_argument(
        "--no-cache",
        action="store_true",
        help="Force fresh Reducto API calls instead of reusing local SHA-256 job caches.",
    )
    parser.add_argument(
        "--offline-fixtures",
        action="store_true",
        help="Build audit PDFs and Excel workbooks offline from tests/fixtures/*.json without API calls.",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Fail Gate 1 and Gate 2 on advisory WARNINGs as well as accounting FAILs and open ERRORs.",
    )
    args = parser.parse_args()

    cfg = load_config(require_api_key=not args.offline_fixtures)
    _, reports, _ = run_pipeline(
        cfg,
        use_cache=not args.no_cache,
        offline_fixtures=args.offline_fixtures,
        strict=args.strict,
    )
    total_fails = sum(r.fail_count for r in reports.values())
    if total_fails > 0:
        raise SystemExit(f"Accounting validation failed with {total_fails} FAIL check(s).")


if __name__ == "__main__":
    main()
