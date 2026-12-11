"""Read-Only Model Context Protocol (MCP) Tool Wrapper for Verified LP Earnings KPIs.

Exposes the approval-gated DuckDB/Parquet dataset (`v_verified_kpis` / `out/lp_verified_kpis.parquet`)
and on-the-fly 2x Retina PDF citation cropping (`get_citation_crop`) so enterprise AI assistants
(Claude, ChatGPT Enterprise, Copilot) query 100% GAAP-reconciled, cited numbers instead of
running raw RAG over financial PDFs.
"""

from __future__ import annotations

import argparse
import re
from typing import Any

import duckdb
from mcp.server.mcpserver import Image, MCPServer

from src.dashboard_shim import DashboardStore, render_citation_crop_png

_FORBIDDEN_SQL_RE = re.compile(
    r"\b("
    r"insert|update|delete|drop|alter|create|replace|truncate|copy|export|"
    r"attach|detach|pragma|install|load|call|set|reset|checkpoint|vacuum|"
    r"read_csv|read_parquet|read_json|read_text|read_blob|parquet_scan|csv_auto|"
    r"glob|getenv|httpfs"
    r")\b",
    re.IGNORECASE,
)


def _validate_readonly_sql(sql: str) -> str:
    cleaned = sql.strip()
    if cleaned.endswith(";"):
        cleaned = cleaned[:-1].strip()
    if not cleaned:
        raise ValueError("SQL query must not be empty.")
    if ";" in cleaned:
        raise ValueError("Multi-statement SQL queries are not permitted.")
    if not re.match(r"^(?:SELECT|WITH)\b", cleaned, re.IGNORECASE):
        raise ValueError("Only read-only SELECT / WITH queries are permitted.")
    m_bad = _FORBIDDEN_SQL_RE.search(cleaned)
    if m_bad:
        raise ValueError(f"Disallowed SQL operation or function: {m_bad.group(1)!r}")
    return cleaned


def run_sandboxed_verified_sql(store: DashboardStore, sql: str) -> list[dict[str, Any]]:
    """Execute a strictly read-only SELECT/WITH query against `verified_kpis` (Parquet-backed)."""
    cleaned = _validate_readonly_sql(sql)
    store.sync_if_needed()
    escaped_pq = str(store.parquet_path).replace("'", "''")

    conn = duckdb.connect(":memory:")
    try:
        conn.execute(f"CREATE TABLE verified_kpis AS SELECT * FROM read_parquet('{escaped_pq}')")
        conn.execute("SET enable_external_access = false;")
        conn.execute("SET lock_configuration = true;")
        cur = conn.execute(cleaned)
        cols = [desc[0] for desc in cur.description]
        return [dict(zip(cols, row, strict=True)) for row in cur.fetchall()]
    finally:
        conn.close()


def fetch_citation_crop_image(
    store: DashboardStore,
    ticker: str,
    metric_id: str,
    period_scope: str | None = None,
) -> Image:
    """Resolve a metric's PDF citation coordinates and return a 2x Retina MCP Image."""
    rec = store.lookup_citation_record(ticker, metric_id, period_scope=period_scope)
    if rec is None:
        raise ValueError(
            f"No citation coordinates found for {ticker.upper()}/{metric_id} (period_scope={period_scope})."
        )
    pdf_path = store.resolve_pdf_for_ticker(ticker)
    if pdf_path is None:
        raise FileNotFoundError(f"No audited or source PDF found for ticker {ticker.upper()}.")

    png_bytes = render_citation_crop_png(
        pdf_path,
        int(rec["source_page"]),
        str(rec["bbox_coords"]),
        audit_state=str(rec.get("audit_state") or "PASS"),
        scale=2.0,
        mode="row",
    )
    return Image(data=png_bytes, format="png")


def create_mcp_server(store: DashboardStore | None = None) -> MCPServer:
    """Create the read-only `LP-Verified-Earnings-BI` MCP server."""
    active_store = store or DashboardStore()
    server = MCPServer("LP-Verified-Earnings-BI")

    @server.tool()
    def query_verified_kpis(
        ticker: str | None = None,
        period_scope: str | None = None,
        metric_search: str | None = None,
        require_signoff: bool = False,
    ) -> list[dict[str, Any]]:
        """Query 100% GAAP-reconciled, approval-gated portfolio KPIs (quarantines all FAIL/REJECTED rows)."""
        return active_store.query_verified_kpis(
            ticker=ticker,
            period_scope=period_scope,
            metric_search=metric_search,
            require_signoff=require_signoff,
        )

    @server.tool()
    def query_verified_sql(sql: str) -> list[dict[str, Any]]:
        """Run a read-only DuckDB SELECT/WITH query over the `verified_kpis` table (Parquet-backed, sandboxed)."""
        return run_sandboxed_verified_sql(active_store, sql)

    @server.tool()
    def get_citation_crop(
        ticker: str,
        metric_id: str,
        period_scope: str | None = None,
    ) -> Image:
        """Return a 2x Retina PNG crop of the exact cited filing table row / footnote + bounding box."""
        return fetch_citation_crop_image(active_store, ticker, metric_id, period_scope=period_scope)

    return server


mcp = create_mcp_server()


def main() -> None:
    parser = argparse.ArgumentParser(description="Run the Read-Only LP Verified Earnings MCP Server.")
    parser.add_argument(
        "--transport",
        choices=("stdio", "sse", "streamable-http"),
        default="stdio",
        help="MCP transport protocol (default: stdio).",
    )
    parser.add_argument(
        "--host",
        default="127.0.0.1",
        help="Bind host for HTTP/SSE transports (default: 127.0.0.1).",
    )
    parser.add_argument(
        "--port",
        type=int,
        default=8001,
        help="Bind port for HTTP/SSE transports (default: 8001, avoiding port 8000 BI shim).",
    )
    args = parser.parse_args()
    if args.transport == "stdio":
        mcp.run(transport="stdio")
    else:
        print(f"Starting LP-Verified-Earnings-BI MCP server ({args.transport}) on http://{args.host}:{args.port}/mcp")
        mcp.run(transport=args.transport, host=args.host, port=args.port)


if __name__ == "__main__":
    main()
