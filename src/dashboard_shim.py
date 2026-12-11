"""Approval-Gated BI & Visual Provenance Shim (FastAPI + DuckDB + PyMuPDF).

Sits directly over `out/LP_Portfolio_Comp_Master.xlsx` (`BI_Fact_Feed` / `tbl_Verified_KPIs`),
`out/validation_report.json`, and `out/{TICKER}_Audited.pdf` to expose:
  1. `GET /api/v1/kpis?format=json|csv|parquet` — approval-gated star-schema feed that
     quarantines any metric where `audit_state == "FAIL"` or `signoff_status == "REJECTED"`.
  2. `GET /api/v1/citation-crop/{ticker}/{metric_id}.png` — on-the-fly 2x Retina PNG crop
     of the exact cited table row / footnote + colored bounding box for BI hover tooltips.
  3. `POST /api/v1/webhooks/workbook-approved` — Phase 2 `@reductoai/xlsx-editor` approval
     webhook applying analyst overrides, flipping `signoff_status -> APPROVED`, and refreshing
     DuckDB + `out/lp_verified_kpis.parquet`.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import hmac
import io
import json
import os
import threading
from dataclasses import dataclass
from datetime import UTC, datetime
from functools import lru_cache
from pathlib import Path
from typing import Any, Literal

import duckdb
import pymupdf as fitz
import uvicorn
from fastapi import FastAPI, Header, HTTPException, Query, Request, Response
from fastapi.openapi.docs import get_redoc_html, get_swagger_ui_html
from fastapi.responses import FileResponse, HTMLResponse
from openpyxl import load_workbook
from pydantic import BaseModel, ConfigDict

from src.audit_framework import ExcelSheetEvaluator
from src.config import DEFAULT_PARQUET_FILENAME, OUT_DIR, PROJECT_ROOT
from src.excel_writer import BI_FEED_SHEET

ASSETS_DIR = Path(__file__).resolve().parent / "assets"
FAVICON_ICO_PATH = ASSETS_DIR / "favicon.ico"
FAVICON_PNG_PATH = ASSETS_DIR / "favicon-32x32.png"

SCOPE_PRIORITY: tuple[str, ...] = (
    "3M",
    "POINT_IN_TIME",
    "FY",
    "9M",
    "6M",
    "TTM",
    "FORWARD_3M",
)

SPOTLIGHT_RGB: dict[str, tuple[float, float, float]] = {
    "PASS": (0x16 / 255.0, 0xA3 / 255.0, 0x4A / 255.0),       # Emerald #16A34A
    "EXPLAINED": (0xD9 / 255.0, 0x77 / 255.0, 0x06 / 255.0),  # Amber   #D97706
    "DERIVED": (0x25 / 255.0, 0x63 / 255.0, 0xEB / 255.0),    # Blue    #2563EB
    "FAIL": (0xDC / 255.0, 0x26 / 255.0, 0x26 / 255.0),       # Crimson #DC2626
}

VALIDATION_CATEGORY_TO_TABS: dict[str, tuple[str, ...]] = {
    "Income Statement": ("Financials",),
    "EPS & Share Count": ("Financials",),
    "Segments": ("Segments",),
    "Disaggregated Revenue": ("Segments",),
    "Balance Sheet": ("Cash Flow",),
    "Cash Flow & Liquidity": ("Cash Flow",),
    "Debt & Footnotes": ("Cash Flow",),
    "Cross-Document Consistency": ("Financials",),
}


@dataclass(frozen=True)
class SyncMetadata:
    """Snapshot metadata produced after each workbook -> DuckDB -> Parquet sync."""

    workbook_path: str
    workbook_sha256: str
    parquet_path: str
    synced_at: str
    total_rows: int
    verified_count: int
    quarantined_count: int


class ApprovalWebhookPayload(BaseModel):
    """Inbound Phase 2 approval event fired by `@reductoai/xlsx-editor` or analyst workflow."""

    model_config = ConfigDict(extra="ignore")

    approved_by: str
    ticker: str | None = None
    metric_ids: list[str] | None = None
    cell_overrides: dict[str, float | int | str] | None = None
    note: str | None = None


def _file_mtime_ns(path: Path) -> int:
    return path.stat().st_mtime_ns if path.is_file() else 0


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _parse_numeric_eval(raw: Any) -> float | None:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    if isinstance(raw, str):
        s = raw.strip()
        if not s or s.startswith("#"):
            return None
        try:
            return float(s)
        except ValueError:
            return None
    return None


def _split_yoy_eval(raw: Any) -> tuple[float | None, str]:
    if raw is None or raw == "":
        return None, "N/A"
    if isinstance(raw, bool):
        return None, "N/A"
    if isinstance(raw, (int, float)):
        return float(raw), "NUMERIC"
    if isinstance(raw, str):
        s = raw.strip()
        if not s or s.startswith("#"):
            return None, "N/A"
        try:
            return float(s), "NUMERIC"
        except ValueError:
            return None, s
    return None, "N/A"


def _load_failed_checks_by_ticker(validation_json_path: Path) -> dict[str, list[tuple[str, str]]]:
    """Return `{ticker: [(check_id, category), ...]}` for every `FAIL` in `validation_report.json`."""
    if not validation_json_path.is_file():
        return {}
    try:
        data = json.loads(validation_json_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    failed: dict[str, list[tuple[str, str]]] = {}
    if isinstance(data, dict):
        for tkr, rep in data.items():
            if not isinstance(rep, dict):
                continue
            for chk in rep.get("checks", []):
                if isinstance(chk, dict) and str(chk.get("status", "")).upper() == "FAIL":
                    failed.setdefault(str(tkr).upper(), []).append(
                        (str(chk.get("check_id", "")), str(chk.get("category", "")))
                    )
    return failed


def _row_matches_failed_check(
    statement_tab: str,
    metric_id: str,
    failed_checks: list[tuple[str, str]],
) -> str | None:
    """Return quarantine reason if a `validation_report.json` FAIL covers this row's tab or metric."""
    low_metric = metric_id.lower()
    for check_id, category in failed_checks:
        low_chk = check_id.lower()
        tabs = VALIDATION_CATEGORY_TO_TABS.get(category, ())
        if statement_tab in tabs:
            return f"validation_report.json check {check_id} ({category}) status=FAIL"
        if low_metric and low_metric in low_chk:
            return f"validation_report.json check {check_id} status=FAIL"
    return None


@lru_cache(maxsize=256)
def _render_crop_cached(
    pdf_path_str: str,
    pdf_mtime_ns: int,
    page_number: int,
    bbox_coords: str,
    audit_state: str,
    scale_rounded: float,
    mode: Literal["row", "cell"],
) -> bytes:
    del pdf_mtime_ns  # Used strictly for cache invalidation when Audited PDF is regenerated
    parts = [float(p.strip()) for p in bbox_coords.split(",")]
    if len(parts) != 4:
        raise ValueError(f"Expected 4 normalized bbox floats, got {bbox_coords!r}")
    left, top, width, height = parts

    src_doc = fitz.open(pdf_path_str)
    try:
        page_idx = page_number - 1
        if page_idx < 0 or page_idx >= len(src_doc):
            raise ValueError(f"Page {page_number} out of bounds for {pdf_path_str} ({len(src_doc)} pages)")

        # Copy single page into an ephemeral in-memory document so on-disk Audited PDF is never mutated
        tmp_doc = fitz.open()
        try:
            tmp_doc.insert_pdf(src_doc, from_page=page_idx, to_page=page_idx)
            page = tmp_doc[0]
            pw, ph = page.rect.width, page.rect.height
            target_rect = fitz.Rect(
                max(0.0, left * pw - 1.5),
                max(0.0, top * ph - 1.5),
                min(pw, (left + width) * pw + 1.5),
                min(ph, (top + height) * ph + 1.5),
            )

            rgb = SPOTLIGHT_RGB.get(audit_state.upper(), SPOTLIGHT_RGB["PASS"])
            shape = page.new_shape()
            shape.draw_rect(target_rect)
            shape.finish(color=rgb, fill=None, width=1.8)
            shape.commit()

            if mode == "cell":
                pad = 14.0
                clip_rect = fitz.Rect(
                    max(0.0, target_rect.x0 - pad),
                    max(0.0, target_rect.y0 - pad),
                    min(pw, target_rect.x1 + pad),
                    min(ph, target_rect.y1 + pad),
                )
            else:
                pad_top = max(22.0, 0.028 * ph)
                pad_bottom = max(26.0, 0.035 * ph)
                clip_rect = fitz.Rect(
                    max(0.0, min(0.04 * pw, target_rect.x0 - 16.0)),
                    max(0.0, target_rect.y0 - pad_top),
                    min(pw, max(0.96 * pw, target_rect.x1 + 16.0)),
                    min(ph, target_rect.y1 + pad_bottom),
                )

            pix = page.get_pixmap(
                matrix=fitz.Matrix(scale_rounded, scale_rounded),
                clip=clip_rect,
                annots=True,
            )
            return pix.tobytes("png")
        finally:
            tmp_doc.close()
    finally:
        src_doc.close()


def render_citation_crop_png(
    pdf_path: Path,
    page_number: int,
    bbox_coords: str,
    *,
    audit_state: str = "PASS",
    scale: float = 2.0,
    mode: Literal["row", "cell"] = "row",
) -> bytes:
    """Render a 2x Retina PNG crop of the exact cited table row or footnote + colored bounding box."""
    if not pdf_path.is_file():
        raise FileNotFoundError(f"Citation PDF not found: {pdf_path}")
    clamped_scale = max(1.0, min(4.0, float(scale)))
    return _render_crop_cached(
        str(pdf_path.resolve()),
        _file_mtime_ns(pdf_path),
        int(page_number),
        bbox_coords.strip(),
        audit_state.upper(),
        round(clamped_scale, 2),
        mode,
    )


class DashboardStore:
    """Thread-safe DuckDB + Parquet store backed by live cross-sheet evaluation of `BI_Fact_Feed`."""

    def __init__(
        self,
        *,
        workbook_path: Path | None = None,
        validation_json_path: Path | None = None,
        out_dir: Path | None = None,
        parquet_path: Path | None = None,
        base_url: str = "http://localhost:8000",
    ) -> None:
        self.out_dir = (out_dir or OUT_DIR).resolve()
        self.workbook_path = (workbook_path or (self.out_dir / "LP_Portfolio_Comp_Master.xlsx")).resolve()
        self.validation_json_path = (validation_json_path or (self.out_dir / "validation_report.json")).resolve()
        self.parquet_path = (parquet_path or (self.out_dir / DEFAULT_PARQUET_FILENAME)).resolve()
        self.approval_log_path = self.out_dir / "approval_audit_log.jsonl"
        self.base_url = base_url.rstrip("/")

        self._lock = threading.RLock()
        self._conn = duckdb.connect(":memory:")
        self._last_sig: tuple[int, int] | None = None
        self._meta: SyncMetadata | None = None

    def close(self) -> None:
        with self._lock:
            self._conn.close()

    def resolve_pdf_for_ticker(self, ticker: str) -> Path | None:
        tkr = ticker.upper()
        candidates = [
            self.out_dir / f"{tkr}_Audited.pdf",
            self.workbook_path.parent / f"{tkr}_Audited.pdf",
        ]
        if tkr == "AMZN":
            candidates.append(PROJECT_ROOT / "AMZN-Q4-2024-Earnings-Release.pdf")
        elif tkr == "AAPL":
            candidates.extend(
                [
                    PROJECT_ROOT / "_10-Q-Q3-2024-As-Filed.pdf",
                    PROJECT_ROOT / "AAPL-10-Q-Q3-2024-As-Filed.pdf",
                ]
            )
        for cand in candidates:
            if cand.is_file():
                return cand
        return None

    def sync_if_needed(self, *, force: bool = False) -> SyncMetadata:
        with self._lock:
            if not self.workbook_path.is_file():
                raise FileNotFoundError(
                    f"Master workbook not found at {self.workbook_path}. "
                    "Run `uv run python -m src.pipeline --offline-fixtures` first."
                )
            cur_sig = (
                _file_mtime_ns(self.workbook_path),
                _file_mtime_ns(self.validation_json_path),
            )
            if not force and self._last_sig == cur_sig and self._meta is not None:
                return self._meta

            wb = load_workbook(self.workbook_path, data_only=False)
            if BI_FEED_SHEET not in wb.sheetnames:
                raise ValueError(f"Workbook {self.workbook_path.name} is missing '{BI_FEED_SHEET}' worksheet.")

            evaluators: dict[str, ExcelSheetEvaluator] = {}
            shared_visiting: set[tuple[str, str]] = set()
            for sname in wb.sheetnames:
                evaluators[sname] = ExcelSheetEvaluator(
                    wb[sname], peer_evaluators=evaluators, shared_visiting=shared_visiting
                )

            ws_bi = wb[BI_FEED_SHEET]
            ev_bi = evaluators[BI_FEED_SHEET]
            failed_by_ticker = _load_failed_checks_by_ticker(self.validation_json_path)

            records: list[tuple[Any, ...]] = []
            for r in range(2, ws_bi.max_row + 1):
                ticker = str(ws_bi.cell(row=r, column=1).value or "").strip().upper()
                metric_id = str(ws_bi.cell(row=r, column=6).value or "").strip()
                if not ticker or not metric_id:
                    continue

                period_end = str(ws_bi.cell(row=r, column=2).value or "").strip()
                fiscal_label = str(ws_bi.cell(row=r, column=3).value or "").strip()
                period_scope = str(ws_bi.cell(row=r, column=4).value or "").strip()
                statement_tab = str(ws_bi.cell(row=r, column=5).value or "").strip()

                val_eval = ev_bi.eval_cell(f"G{r}")
                val_num = _parse_numeric_eval(val_eval)

                unit = str(ws_bi.cell(row=r, column=8).value or "").strip()

                yoy_eval = ev_bi.eval_cell(f"I{r}")
                yoy_num, yoy_status = _split_yoy_eval(yoy_eval)

                raw_audit_state = str(ws_bi.cell(row=r, column=10).value or "PASS").strip().upper()
                num_conf_raw = ws_bi.cell(row=r, column=11).value
                num_conf = float(num_conf_raw) if isinstance(num_conf_raw, (int, float)) else None

                src_page_raw = ws_bi.cell(row=r, column=12).value
                src_page = int(src_page_raw) if isinstance(src_page_raw, (int, float)) else None

                bbox_raw = ws_bi.cell(row=r, column=13).value
                bbox_coords = str(bbox_raw).strip() if bbox_raw else None

                signoff_status = str(ws_bi.cell(row=r, column=14).value or "PENDING_REVIEW").strip().upper()

                effective_state = raw_audit_state
                quarantine_reason: str | None = None
                if raw_audit_state == "FAIL":
                    quarantine_reason = "BI_Fact_Feed audit_state == FAIL"
                elif signoff_status in ("REJECTED", "QUARANTINED"):
                    quarantine_reason = f"Analyst signoff_status == {signoff_status}"
                elif ticker in failed_by_ticker:
                    reason = _row_matches_failed_check(statement_tab, metric_id, failed_by_ticker[ticker])
                    if reason:
                        effective_state = "FAIL"
                        quarantine_reason = reason

                crop_url = (
                    f"{self.base_url}/api/v1/citation-crop/{ticker}/{metric_id}.png?period_scope={period_scope}"
                    if (src_page is not None and bbox_coords)
                    else None
                )

                records.append(
                    (
                        ticker,
                        period_end,
                        fiscal_label,
                        period_scope,
                        statement_tab,
                        metric_id,
                        val_num,
                        unit,
                        yoy_num,
                        yoy_status,
                        raw_audit_state,
                        effective_state,
                        num_conf,
                        src_page,
                        bbox_coords,
                        signoff_status,
                        crop_url,
                        quarantine_reason,
                    )
                )

            self._conn.execute("DROP VIEW IF EXISTS v_verified_kpis")
            self._conn.execute("DROP VIEW IF EXISTS v_quarantined_kpis")
            self._conn.execute("DROP TABLE IF EXISTS kpis_all")
            self._conn.execute(
                """
                CREATE TABLE kpis_all (
                    ticker VARCHAR,
                    period_end VARCHAR,
                    fiscal_label VARCHAR,
                    period_scope VARCHAR,
                    statement_tab VARCHAR,
                    metric_id VARCHAR,
                    value_millions DOUBLE,
                    unit VARCHAR,
                    yoy_pct DOUBLE,
                    yoy_status VARCHAR,
                    audit_state VARCHAR,
                    effective_audit_state VARCHAR,
                    numerical_confidence DOUBLE,
                    source_page INTEGER,
                    bbox_coords VARCHAR,
                    signoff_status VARCHAR,
                    citation_crop_url VARCHAR,
                    quarantine_reason VARCHAR
                )
                """
            )
            if records:
                self._conn.executemany(
                    """
                    INSERT INTO kpis_all VALUES (
                        ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                    )
                    """,
                    records,
                )

            self._conn.execute(
                """
                CREATE OR REPLACE VIEW v_verified_kpis AS
                SELECT
                    ticker,
                    period_end,
                    fiscal_label,
                    period_scope,
                    statement_tab,
                    metric_id,
                    value_millions,
                    unit,
                    yoy_pct,
                    yoy_status,
                    effective_audit_state AS audit_state,
                    numerical_confidence,
                    source_page,
                    bbox_coords,
                    signoff_status,
                    citation_crop_url
                FROM kpis_all
                WHERE effective_audit_state IN ('PASS', 'DERIVED', 'EXPLAINED')
                  AND COALESCE(signoff_status, 'PENDING_REVIEW') NOT IN ('REJECTED', 'QUARANTINED')
                  AND value_millions IS NOT NULL
                """
            )

            self._conn.execute(
                """
                CREATE OR REPLACE VIEW v_quarantined_kpis AS
                SELECT
                    ticker,
                    period_end,
                    fiscal_label,
                    period_scope,
                    statement_tab,
                    metric_id,
                    value_millions,
                    unit,
                    effective_audit_state AS audit_state,
                    signoff_status,
                    source_page,
                    quarantine_reason
                FROM kpis_all
                WHERE effective_audit_state = 'FAIL'
                   OR COALESCE(signoff_status, '') IN ('REJECTED', 'QUARANTINED')
                """
            )

            # Atomic Parquet materialization via DuckDB native ZSTD writer
            self.parquet_path.parent.mkdir(parents=True, exist_ok=True)
            staging_pq = self.parquet_path.parent / f".staging_{os.getpid()}_{self.parquet_path.name}"
            escaped_pq = str(staging_pq).replace("'", "''")
            try:
                self._conn.execute(
                    f"""
                    COPY (
                        SELECT * FROM v_verified_kpis
                        ORDER BY ticker, statement_tab, period_scope, metric_id
                    ) TO '{escaped_pq}' (FORMAT PARQUET, COMPRESSION ZSTD)
                    """
                )
                staging_pq.replace(self.parquet_path)
            except Exception:
                if staging_pq.exists():
                    staging_pq.unlink()
                raise

            ver_cnt = int(self._conn.execute("SELECT COUNT(*) FROM v_verified_kpis").fetchone()[0])
            quar_cnt = int(self._conn.execute("SELECT COUNT(*) FROM v_quarantined_kpis").fetchone()[0])
            self._last_sig = cur_sig
            self._meta = SyncMetadata(
                workbook_path=str(self.workbook_path),
                workbook_sha256=_sha256_file(self.workbook_path),
                parquet_path=str(self.parquet_path),
                synced_at=datetime.now(UTC).isoformat(),
                total_rows=len(records),
                verified_count=ver_cnt,
                quarantined_count=quar_cnt,
            )
            return self._meta

    def query_verified_kpis(
        self,
        *,
        ticker: str | None = None,
        period_scope: str | None = None,
        statement_tab: str | None = None,
        metric_search: str | None = None,
        require_signoff: bool = False,
    ) -> list[dict[str, Any]]:
        self.sync_if_needed()
        clauses: list[str] = []
        params: list[Any] = []
        if ticker:
            clauses.append("ticker = ?")
            params.append(ticker.strip().upper())
        if period_scope:
            clauses.append("period_scope = ?")
            params.append(period_scope.strip().upper())
        if statement_tab:
            clauses.append("LOWER(statement_tab) = LOWER(?)")
            params.append(statement_tab.strip())
        if metric_search:
            clauses.append("LOWER(metric_id) LIKE ?")
            params.append(f"%{metric_search.strip().lower()}%")
        if require_signoff:
            clauses.append("signoff_status = 'APPROVED'")

        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        sql = f"""
            SELECT * FROM v_verified_kpis
            {where_sql}
            ORDER BY ticker, statement_tab, period_scope, metric_id
        """
        with self._lock:
            cur = self._conn.execute(sql, params)
            cols = [desc[0] for desc in cur.description]
            return [dict(zip(cols, row, strict=True)) for row in cur.fetchall()]

    def query_quarantined_kpis(self, *, ticker: str | None = None) -> list[dict[str, Any]]:
        self.sync_if_needed()
        clauses = ["ticker = ?"] if ticker else []
        params = [ticker.strip().upper()] if ticker else []
        where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
        with self._lock:
            cur = self._conn.execute(
                f"SELECT * FROM v_quarantined_kpis {where_sql} ORDER BY ticker, period_scope, metric_id",
                params,
            )
            cols = [desc[0] for desc in cur.description]
            return [dict(zip(cols, row, strict=True)) for row in cur.fetchall()]

    def lookup_citation_record(
        self,
        ticker: str,
        metric_id: str,
        *,
        period_scope: str | None = None,
    ) -> dict[str, Any] | None:
        self.sync_if_needed()
        params: list[Any] = [ticker.strip().upper(), metric_id.strip()]
        scope_clause = ""
        if period_scope:
            scope_clause = "AND period_scope = ?"
            params.append(period_scope.strip().upper())

        sql = f"""
            SELECT
                ticker, period_scope, metric_id, effective_audit_state AS audit_state,
                source_page, bbox_coords
            FROM kpis_all
            WHERE ticker = ? AND metric_id = ? {scope_clause}
              AND source_page IS NOT NULL AND bbox_coords IS NOT NULL
        """
        with self._lock:
            cur = self._conn.execute(sql, params)
            cols = [desc[0] for desc in cur.description]
            rows = [dict(zip(cols, row, strict=True)) for row in cur.fetchall()]
        if not rows:
            return None
        if len(rows) == 1:
            return rows[0]
        rank = {sc: idx for idx, sc in enumerate(SCOPE_PRIORITY)}
        rows.sort(key=lambda r: rank.get(str(r.get("period_scope", "")), 99))
        return rows[0]

    def apply_approval_webhook(self, payload: ApprovalWebhookPayload) -> dict[str, Any]:
        """Apply analyst overrides / `APPROVED` sign-off to workbook, log audit event, and resync."""
        with self._lock:
            if not self.workbook_path.is_file():
                raise FileNotFoundError(f"Workbook not found: {self.workbook_path}")

            wb = load_workbook(self.workbook_path, data_only=False)
            updated_cells = 0
            if payload.cell_overrides:
                for ref, new_val in payload.cell_overrides.items():
                    if "!" not in ref:
                        continue
                    sheet_part, coord = ref.split("!", 1)
                    sheet_name = sheet_part.strip().strip("'")
                    if sheet_name in wb.sheetnames:
                        wb[sheet_name][coord.strip().upper()].value = new_val
                        updated_cells += 1

            updated_signoffs = 0
            if BI_FEED_SHEET in wb.sheetnames:
                ws_bi = wb[BI_FEED_SHEET]
                tkr_filter = payload.ticker.strip().upper() if payload.ticker else None
                metric_set = set(payload.metric_ids) if payload.metric_ids else None
                for r in range(2, ws_bi.max_row + 1):
                    r_tkr = str(ws_bi.cell(row=r, column=1).value or "").strip().upper()
                    r_mid = str(ws_bi.cell(row=r, column=6).value or "").strip()
                    r_state = str(ws_bi.cell(row=r, column=10).value or "").strip().upper()
                    if not r_tkr or not r_mid or r_state == "FAIL":
                        continue
                    if tkr_filter and r_tkr != tkr_filter:
                        continue
                    if metric_set is not None and r_mid not in metric_set:
                        continue
                    ws_bi.cell(row=r, column=14).value = "APPROVED"
                    updated_signoffs += 1

            staging_wb = self.workbook_path.parent / f".staging_{os.getpid()}_{self.workbook_path.name}"
            try:
                wb.save(staging_wb)
                staging_wb.replace(self.workbook_path)
            except Exception:
                if staging_wb.exists():
                    staging_wb.unlink()
                raise

            meta = self.sync_if_needed(force=True)
            event = {
                "timestamp": datetime.now(UTC).isoformat(),
                "approved_by": payload.approved_by,
                "ticker": payload.ticker,
                "updated_cells": updated_cells,
                "updated_signoffs": updated_signoffs,
                "verified_count": meta.verified_count,
                "quarantined_count": meta.quarantined_count,
                "workbook_sha256": meta.workbook_sha256,
                "note": payload.note,
            }
            self.approval_log_path.parent.mkdir(parents=True, exist_ok=True)
            with self.approval_log_path.open("a", encoding="utf-8") as f:
                f.write(json.dumps(event) + "\n")
            return event


def _verify_webhook_signature(raw_body: bytes, signature_header: str | None) -> None:
    secret = os.environ.get("REDUCTO_WEBHOOK_SECRET", "").strip()
    if not secret:
        return
    if not signature_header:
        raise HTTPException(status_code=401, detail="Missing X-Reducto-Signature header.")
    expected = hmac.new(secret.encode("utf-8"), raw_body, hashlib.sha256).hexdigest()
    provided = signature_header.removeprefix("sha256=").strip()
    if not hmac.compare_digest(expected, provided):
        raise HTTPException(status_code=401, detail="Invalid X-Reducto-Signature HMAC digest.")


def create_dashboard_app(store: DashboardStore | None = None) -> FastAPI:
    """Create the plug-and-play FastAPI BI & Visual Provenance Shim application."""
    active_store = store or DashboardStore()
    api = FastAPI(
        title="LP Verified Earnings BI & Visual Provenance Shim",
        version="1.0.0",
        description="Approval-gated DuckDB/Parquet KPI feed and 2x Retina PDF citation-crop tooltips.",
        docs_url=None,
        redoc_url=None,
    )
    api.state.store = active_store

    @api.get("/favicon.ico", include_in_schema=False)
    def favicon_ico() -> FileResponse:
        if not FAVICON_ICO_PATH.is_file():
            raise HTTPException(status_code=404, detail="Favicon not found.")
        return FileResponse(
            FAVICON_ICO_PATH,
            media_type="image/x-icon",
            headers={"Cache-Control": "public, max-age=86400"},
        )

    @api.get("/favicon-32x32.png", include_in_schema=False)
    def favicon_png() -> FileResponse:
        if not FAVICON_PNG_PATH.is_file():
            raise HTTPException(status_code=404, detail="Favicon PNG not found.")
        return FileResponse(
            FAVICON_PNG_PATH,
            media_type="image/png",
            headers={"Cache-Control": "public, max-age=86400"},
        )

    @api.get("/docs", include_in_schema=False)
    def custom_swagger_ui() -> HTMLResponse:
        return get_swagger_ui_html(
            openapi_url=api.openapi_url or "/openapi.json",
            title=f"{api.title} — Swagger UI",
            swagger_favicon_url="/favicon-32x32.png",
        )

    @api.get("/redoc", include_in_schema=False)
    def custom_redoc() -> HTMLResponse:
        return get_redoc_html(
            openapi_url=api.openapi_url or "/openapi.json",
            title=f"{api.title} — ReDoc",
            redoc_favicon_url="/favicon-32x32.png",
        )

    @api.get("/api/v1/health")
    def health() -> dict[str, Any]:
        meta = active_store.sync_if_needed()
        return {
            "status": "ok",
            "workbook_path": meta.workbook_path,
            "workbook_sha256": meta.workbook_sha256,
            "parquet_path": meta.parquet_path,
            "synced_at": meta.synced_at,
            "total_rows": meta.total_rows,
            "verified_count": meta.verified_count,
            "quarantined_count": meta.quarantined_count,
        }

    @api.get("/api/v1/kpis")
    def get_kpis(
        format: Literal["json", "csv", "parquet"] = Query(default="json"),
        ticker: str | None = Query(default=None),
        period_scope: str | None = Query(default=None),
        statement_tab: str | None = Query(default=None),
        require_signoff: bool = Query(default=False),
    ) -> Any:
        rows = active_store.query_verified_kpis(
            ticker=ticker,
            period_scope=period_scope,
            statement_tab=statement_tab,
            require_signoff=require_signoff,
        )
        if format == "json":
            return rows

        if format == "csv":
            buf = io.StringIO()
            fieldnames = list(rows[0].keys()) if rows else [
                "ticker", "period_end", "fiscal_label", "period_scope", "statement_tab",
                "metric_id", "value_millions", "unit", "yoy_pct", "yoy_status",
                "audit_state", "numerical_confidence", "source_page", "bbox_coords",
                "signoff_status", "citation_crop_url",
            ]
            writer = csv.DictWriter(buf, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(rows)
            return Response(
                content=buf.getvalue(),
                media_type="text/csv; charset=utf-8",
                headers={"Content-Disposition": 'inline; filename="lp_verified_kpis.csv"'},
            )

        # Parquet response (full table or filtered subset)
        if not any((ticker, period_scope, statement_tab, require_signoff)) and active_store.parquet_path.is_file():
            return Response(
                content=active_store.parquet_path.read_bytes(),
                media_type="application/vnd.apache.parquet",
                headers={"Content-Disposition": 'attachment; filename="lp_verified_kpis.parquet"'},
            )
        tmp_pq = active_store.out_dir / f".resp_{os.getpid()}_{threading.get_ident()}.parquet"
        try:
            with active_store._lock:
                clauses: list[str] = []
                params: list[Any] = []
                if ticker:
                    clauses.append("ticker = ?")
                    params.append(ticker.strip().upper())
                if period_scope:
                    clauses.append("period_scope = ?")
                    params.append(period_scope.strip().upper())
                if statement_tab:
                    clauses.append("LOWER(statement_tab) = LOWER(?)")
                    params.append(statement_tab.strip())
                if require_signoff:
                    clauses.append("signoff_status = 'APPROVED'")
                where_sql = f"WHERE {' AND '.join(clauses)}" if clauses else ""
                active_store._conn.execute(
                    f"CREATE OR REPLACE TEMP TABLE _filtered_export AS SELECT * FROM v_verified_kpis {where_sql}",
                    params,
                )
                escaped = str(tmp_pq).replace("'", "''")
                active_store._conn.execute(f"COPY _filtered_export TO '{escaped}' (FORMAT PARQUET, COMPRESSION ZSTD)")
            return Response(
                content=tmp_pq.read_bytes(),
                media_type="application/vnd.apache.parquet",
                headers={"Content-Disposition": 'attachment; filename="lp_verified_kpis.parquet"'},
            )
        finally:
            if tmp_pq.exists():
                tmp_pq.unlink()

    @api.get("/api/v1/quarantine")
    def get_quarantine(ticker: str | None = Query(default=None)) -> list[dict[str, Any]]:
        return active_store.query_quarantined_kpis(ticker=ticker)

    @api.get("/api/v1/citation-crop/{ticker}/{metric_id}.png")
    def get_citation_crop(
        ticker: str,
        metric_id: str,
        request: Request,
        period_scope: str | None = Query(default=None),
        scale: float = Query(default=2.0, ge=1.0, le=4.0),
        mode: Literal["row", "cell"] = Query(default="row"),
    ) -> Response:
        rec = active_store.lookup_citation_record(ticker, metric_id, period_scope=period_scope)
        if rec is None:
            raise HTTPException(
                status_code=404,
                detail=f"No PDF citation coordinates found for {ticker.upper()}/{metric_id} (period_scope={period_scope}).",
            )
        pdf_path = active_store.resolve_pdf_for_ticker(ticker)
        if pdf_path is None:
            raise HTTPException(
                status_code=404,
                detail=f"No audited or source PDF found for ticker {ticker.upper()}.",
            )

        etag_src = f"{pdf_path.name}:{_file_mtime_ns(pdf_path)}:{rec['source_page']}:{rec['bbox_coords']}:{scale:.2f}:{mode}"
        etag = f'"{hashlib.sha256(etag_src.encode("utf-8")).hexdigest()[:24]}"'
        if request.headers.get("if-none-match") == etag:
            return Response(status_code=304, headers={"ETag": etag, "Cache-Control": "public, max-age=3600"})

        png_bytes = render_citation_crop_png(
            pdf_path,
            int(rec["source_page"]),
            str(rec["bbox_coords"]),
            audit_state=str(rec.get("audit_state") or "PASS"),
            scale=scale,
            mode=mode,
        )
        return Response(
            content=png_bytes,
            media_type="image/png",
            headers={
                "ETag": etag,
                "Cache-Control": "public, max-age=3600",
                "X-Citation-Page": str(rec["source_page"]),
                "X-Audit-State": str(rec.get("audit_state") or "PASS"),
            },
        )

    @api.post("/api/v1/webhooks/workbook-approved")
    async def webhook_workbook_approved(
        request: Request,
        x_reducto_signature: str | None = Header(default=None),
    ) -> dict[str, Any]:
        raw_body = await request.body()
        _verify_webhook_signature(raw_body, x_reducto_signature)
        payload = ApprovalWebhookPayload.model_validate_json(raw_body)
        return active_store.apply_approval_webhook(payload)

    return api


app = create_dashboard_app()


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the LP Verified BI & Visual Provenance FastAPI + DuckDB Shim.")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=8000, help="Bind port (default: 8000)")
    parser.add_argument(
        "--export-parquet-only",
        action="store_true",
        help="Sync workbook -> DuckDB -> out/lp_verified_kpis.parquet and exit without starting HTTP server.",
    )
    args = parser.parse_args()

    store = DashboardStore(base_url=f"http://{args.host}:{args.port}")
    meta = store.sync_if_needed(force=True)
    if args.export_parquet_only:
        print(
            f"Exported {meta.verified_count} verified KPIs ({meta.quarantined_count} quarantined) "
            f"to {meta.parquet_path}"
        )
        return

    uvicorn.run(create_dashboard_app(store), host=args.host, port=args.port)


if __name__ == "__main__":
    main()
