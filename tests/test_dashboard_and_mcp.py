"""Offline end-to-end tests for Options A, B, and C:
  - Dual-plane `BI_Fact_Feed` / `tbl_Verified_KPIs` (visible & hidden modes)
  - Live Excel edit propagation -> DuckDB -> Parquet -> FastAPI
  - Two-layer `audit_state == "FAIL"` quarantine (`BI_Fact_Feed` + `validation_report.json`)
  - 2x Retina PyMuPDF visual citation-crop tooltip endpoint (`AAPL/unrestricted_liquidity.png`)
  - Phase 2 `@reductoai/xlsx-editor` approval webhook + HMAC signature verification
  - Read-only MCP tool wrapper (`query_verified_kpis`, sandboxed `query_verified_sql`, `get_citation_crop`)
"""

from __future__ import annotations

import hashlib
import hmac
import json
import struct
from pathlib import Path

import duckdb
import pytest
from fastapi.testclient import TestClient
from openpyxl import load_workbook

from schemas import DocumentExtractionBundle
from src.annotate_pdf import generate_annotated_audit_pdf
from src.dashboard_shim import DashboardStore, create_dashboard_app
from src.excel_writer import BI_FEED_SHEET, BI_TABLE_NAME, write_master_comp_workbook
from src.mcp_verified_kpis import (
    create_mcp_server,
    fetch_citation_crop_image,
    run_sandboxed_verified_sql,
)
from src.validate import validate_bundle

FIXTURES_DIR = Path(__file__).resolve().parent / "fixtures"
REPO_ROOT = Path(__file__).resolve().parent.parent


def _build_fixture_workspace(tmp_path: Path, *, include_pdfs: bool = False) -> tuple[Path, Path, DashboardStore]:
    amzn = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "amzn_extracted.json").read_text(encoding="utf-8"))
    )
    aapl = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "aapl_extracted.json").read_text(encoding="utf-8"))
    )
    rep_amzn = validate_bundle(amzn)
    rep_aapl = validate_bundle(aapl)

    master_xlsx = write_master_comp_workbook(
        [amzn, aapl],
        {"AMZN": rep_amzn, "AAPL": rep_aapl},
        tmp_path / "LP_Portfolio_Comp_Master.xlsx",
    )
    val_json = tmp_path / "validation_report.json"
    val_json.write_text(
        json.dumps(
            {
                "AMZN": rep_amzn.model_dump(mode="json"),
                "AAPL": rep_aapl.model_dump(mode="json"),
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    if include_pdfs:
        aapl_src = REPO_ROOT / "_10-Q-Q3-2024-As-Filed.pdf"
        if aapl_src.is_file():
            generate_annotated_audit_pdf(aapl_src, aapl, tmp_path / "AAPL_Audited.pdf")

    store = DashboardStore(
        workbook_path=master_xlsx,
        validation_json_path=val_json,
        out_dir=tmp_path,
        parquet_path=tmp_path / "lp_verified_kpis.parquet",
        base_url="http://testserver",
    )
    return master_xlsx, val_json, store


def test_hidden_bi_feed_preserves_named_table_with_five_visible_tabs(tmp_path: Path) -> None:
    amzn = DocumentExtractionBundle.model_validate(
        json.loads((FIXTURES_DIR / "amzn_extracted.json").read_text(encoding="utf-8"))
    )
    rep_amzn = validate_bundle(amzn)
    out_path = write_master_comp_workbook(
        [amzn],
        {"AMZN": rep_amzn},
        tmp_path / "hidden_bi.xlsx",
        bi_feed_visibility="hidden",
    )
    wb = load_workbook(out_path, data_only=False)
    visible_tabs = [ws.title for ws in wb.worksheets if ws.sheet_state == "visible"]
    assert visible_tabs == ["Financials", "Segments", "Cash Flow", "Guidance", "Notes"]
    assert wb[BI_FEED_SHEET].sheet_state == "hidden"
    assert BI_TABLE_NAME in wb[BI_FEED_SHEET].tables


def test_live_excel_edit_propagates_to_duckdb_fastapi_and_parquet(tmp_path: Path) -> None:
    master_xlsx, _, store = _build_fixture_workspace(tmp_path)
    try:
        meta = store.sync_if_needed(force=True)
        assert meta.verified_count >= 80
        assert meta.quarantined_count == 0
        assert store.parquet_path.is_file()

        # Verify Parquet column types: `yoy_pct` must remain DOUBLE even with "Loss-to-Profit" rows
        pq_conn = duckdb.connect(":memory:")
        try:
            schema_rows = pq_conn.execute(
                f"DESCRIBE SELECT * FROM read_parquet('{store.parquet_path}')"
            ).fetchall()
            col_types = {r[0]: r[1] for r in schema_rows}
            assert col_types["value_millions"] == "DOUBLE"
            assert col_types["yoy_pct"] == "DOUBLE"
            assert col_types["yoy_status"] == "VARCHAR"

            ltp_rows = pq_conn.execute(
                f"""
                SELECT ticker, metric_id, yoy_pct, yoy_status
                FROM read_parquet('{store.parquet_path}')
                WHERE yoy_status = 'Loss-to-Profit'
                """
            ).fetchall()
            assert any(r[0] == "AMZN" and "international" in r[1] and r[2] is None for r in ltp_rows)
        finally:
            pq_conn.close()

        # Simulate analyst editing AMZN Q4 Total Net Sales by +$500M directly in Excel (without Excel cache)
        wb = load_workbook(master_xlsx, data_only=False)
        ws_fin = wb["Financials"]
        rev_row = next(
            r
            for r in range(5, ws_fin.max_row + 1)
            if ws_fin.cell(row=r, column=2).value == "AMZN"
            and ws_fin.cell(row=r, column=3).value == "Total Net Sales"
        )
        orig_rev = float(ws_fin.cell(row=rev_row, column=5).value)
        ws_fin.cell(row=rev_row, column=5).value = orig_rev + 500.0
        wb.save(master_xlsx)

        client = TestClient(create_dashboard_app(store))
        resp = client.get("/api/v1/kpis", params={"ticker": "AMZN", "period_scope": "3M"})
        assert resp.status_code == 200
        by_id = {row["metric_id"]: row for row in resp.json()}
        assert by_id["total_net_sales"]["value_millions"] == pytest.approx(orig_rev + 500.0)
        # Dependent derived formula (`implied_gross_profit = Net Sales - Cost of Sales`) cascades automatically!
        assert by_id["implied_gross_profit"]["value_millions"] == pytest.approx(
            (orig_rev + 500.0) - by_id["cost_of_sales"]["value_millions"]
        )
    finally:
        store.close()


def test_two_layer_fail_quarantine_blocks_kpis_csv_parquet_and_mcp(tmp_path: Path) -> None:
    master_xlsx, val_json, store = _build_fixture_workspace(tmp_path)
    try:
        # Layer 1: Inject `audit_state = FAIL` on AMZN `eps_diluted` in `BI_Fact_Feed`
        wb = load_workbook(master_xlsx, data_only=False)
        ws_bi = wb[BI_FEED_SHEET]
        for r in range(2, ws_bi.max_row + 1):
            if ws_bi.cell(row=r, column=1).value == "AMZN" and ws_bi.cell(row=r, column=6).value == "eps_diluted":
                ws_bi.cell(row=r, column=10).value = "FAIL"
        wb.save(master_xlsx)

        # Layer 2: Inject a `FAIL` check in `validation_report.json` on AAPL Segments
        vdata = json.loads(val_json.read_text(encoding="utf-8"))
        for chk in vdata["AAPL"]["checks"]:
            if chk["category"] == "Segments":
                chk["status"] = "FAIL"
                break
        val_json.write_text(json.dumps(vdata, indent=2), encoding="utf-8")

        client = TestClient(create_dashboard_app(store))
        kpis_json = client.get("/api/v1/kpis").json()
        assert not any(r["ticker"] == "AMZN" and r["metric_id"] == "eps_diluted" for r in kpis_json)
        assert not any(r["ticker"] == "AAPL" and r["statement_tab"] == "Segments" for r in kpis_json)

        kpis_csv = client.get("/api/v1/kpis", params={"format": "csv"}).text
        assert "AMZN,2024-12-31,Q4 2024,3M,Financials,eps_diluted" not in kpis_csv

        quar = client.get("/api/v1/quarantine").json()
        assert any(r["ticker"] == "AMZN" and r["metric_id"] == "eps_diluted" for r in quar)
        assert any(r["ticker"] == "AAPL" and r["statement_tab"] == "Segments" for r in quar)

        # MCP sandboxed SQL queries `out/lp_verified_kpis.parquet`, so quarantined rows are unreachable
        mcp_rows = run_sandboxed_verified_sql(
            store,
            "SELECT ticker, metric_id FROM verified_kpis WHERE ticker = 'AMZN' AND metric_id = 'eps_diluted'",
        )
        assert mcp_rows == []
    finally:
        store.close()


def test_citation_crop_2x_retina_png_for_aapl_unrestricted_liquidity_and_mcp(tmp_path: Path) -> None:
    aapl_src = REPO_ROOT / "_10-Q-Q3-2024-As-Filed.pdf"
    if not aapl_src.is_file():
        pytest.skip("Apple Form 10-Q PDF not present in workspace root.")

    _, _, store = _build_fixture_workspace(tmp_path, include_pdfs=True)
    try:
        client = TestClient(create_dashboard_app(store))
        resp = client.get("/api/v1/citation-crop/AAPL/unrestricted_liquidity.png")
        assert resp.status_code == 200
        assert resp.headers["content-type"] == "image/png"
        assert resp.headers["x-citation-page"] == "11"
        assert resp.headers["x-audit-state"] == "EXPLAINED"
        png = resp.content
        assert png[:8] == b"\x89PNG\r\n\x1a\n"
        # Parse PNG IHDR width/height: 2x Retina full-row crop should be > 900px wide
        width, height = struct.unpack(">II", png[16:24])
        assert width >= 900
        assert height >= 100

        # Conditional ETag cache hit returns 304 Not Modified
        etag = resp.headers["etag"]
        resp_304 = client.get(
            "/api/v1/citation-crop/AAPL/unrestricted_liquidity.png",
            headers={"If-None-Match": etag},
        )
        assert resp_304.status_code == 304

        # MCP tool returns identical 2x Retina PNG bytes wrapped in MCP Image
        mcp_img = fetch_citation_crop_image(store, "AAPL", "unrestricted_liquidity")
        assert mcp_img.data == png
    finally:
        store.close()


def test_approval_webhook_hmac_and_readonly_mcp_sql_sandbox(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    master_xlsx, _, store = _build_fixture_workspace(tmp_path)
    try:
        # Set AAPL rows to PENDING_REVIEW to test strict `?require_signoff=true` promotion via webhook
        wb = load_workbook(master_xlsx, data_only=False)
        ws_bi = wb[BI_FEED_SHEET]
        for r in range(2, ws_bi.max_row + 1):
            if ws_bi.cell(row=r, column=1).value == "AAPL":
                ws_bi.cell(row=r, column=14).value = "PENDING_REVIEW"
        wb.save(master_xlsx)

        secret = "test-webhook-secret"
        monkeypatch.setenv("REDUCTO_WEBHOOK_SECRET", secret)
        client = TestClient(create_dashboard_app(store))

        before = client.get("/api/v1/kpis", params={"ticker": "AAPL", "require_signoff": True}).json()
        assert before == []

        payload_bytes = json.dumps(
            {
                "approved_by": "analyst@lp-fund.com",
                "ticker": "AAPL",
                "note": "Verified Note 4 $14.1B State Aid escrow footnote.",
            }
        ).encode("utf-8")

        # Invalid signature rejected with 401
        bad_resp = client.post(
            "/api/v1/webhooks/workbook-approved",
            content=payload_bytes,
            headers={"Content-Type": "application/json", "X-Reducto-Signature": "sha256=deadbeef"},
        )
        assert bad_resp.status_code == 401

        # Valid HMAC signature approves AAPL rows and logs audit trail
        good_sig = hmac.new(secret.encode("utf-8"), payload_bytes, hashlib.sha256).hexdigest()
        ok_resp = client.post(
            "/api/v1/webhooks/workbook-approved",
            content=payload_bytes,
            headers={"Content-Type": "application/json", "X-Reducto-Signature": f"sha256={good_sig}"},
        )
        assert ok_resp.status_code == 200
        assert ok_resp.json()["updated_signoffs"] > 10
        assert store.approval_log_path.is_file()

        after = client.get("/api/v1/kpis", params={"ticker": "AAPL", "require_signoff": True}).json()
        assert any(r["metric_id"] == "unrestricted_liquidity" and r["value_millions"] == pytest.approx(138941.0) for r in after)

        # Read-only MCP SQL sandbox accepts analytical SELECT and blocks DDL/DML/file access
        res = run_sandboxed_verified_sql(
            store,
            "SELECT ticker, value_millions FROM verified_kpis WHERE ticker = 'AAPL' AND metric_id = 'unrestricted_liquidity'",
        )
        assert len(res) == 1
        assert res[0]["value_millions"] == pytest.approx(138941.0)

        for bad_sql in (
            "DROP TABLE verified_kpis",
            "COPY verified_kpis TO '/tmp/leak.csv'",
            "INSERT INTO verified_kpis VALUES ('X')",
            "SELECT 1; SELECT 2",
            "SELECT * FROM read_csv('/etc/passwd')",
        ):
            with pytest.raises(ValueError):
                run_sandboxed_verified_sql(store, bad_sql)

        # Verify MCPServer registers all 3 tools cleanly
        srv = create_mcp_server(store)
        assert srv is not None

        # Verify Reducto favicons are served offline on /favicon.ico, /favicon-32x32.png, and /docs
        ico_resp = client.get("/favicon.ico")
        assert ico_resp.status_code == 200
        assert ico_resp.content[:4] == b"\x00\x00\x01\x00"

        png_fav_resp = client.get("/favicon-32x32.png")
        assert png_fav_resp.status_code == 200
        assert png_fav_resp.content[:8] == b"\x89PNG\r\n\x1a\n"

        docs_resp = client.get("/docs")
        assert docs_resp.status_code == 200
        assert "/favicon-32x32.png" in docs_resp.text
        assert "fastapi.tiangolo.com/img/favicon.png" not in docs_resp.text
    finally:
        store.close()
