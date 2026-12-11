"""Configuration, file resolution, and credit-spend guardrails."""

from __future__ import annotations

import os
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path
from typing import Literal

from dotenv import load_dotenv

PROJECT_ROOT = Path(__file__).resolve().parent.parent
CACHE_DIR = PROJECT_ROOT / ".cache"
OUT_DIR = PROJECT_ROOT / "out"
FIXTURES_DIR = PROJECT_ROOT / "tests" / "fixtures"

PARSE_CACHE_FILE = CACHE_DIR / "parse_jobs.json"
TELEMETRY_FILE = OUT_DIR / "run_telemetry.jsonl"
DEFAULT_PARQUET_FILENAME = "lp_verified_kpis.parquet"

BiFeedVisibility = Literal["visible", "hidden"]

DEFAULT_PARSE_MODEL = "r-1"
MINI_PARSE_MODEL = "r-1-mini"

# List pricing per 1,000 pages (USD) per Reducto V3 pricing docs
LIST_PRICE_PER_1K_PAGES: dict[str, Decimal] = {
    "classify": Decimal("7.50"),
    "parse_r1_mini": Decimal("1.00"),
    "parse_r1": Decimal("10.00"),
    "extract_standard": Decimal("20.00"),  # includes parse
    "extract_deep": Decimal("40.00"),  # includes parse
}

AMZN_CANDIDATE_PATHS = (
    PROJECT_ROOT / "AMZN-Q4-2024-Earnings-Release.pdf",
    Path("/workspace/next-role/opps/reducto/AMZN-Q4-2024-Earnings-Release.pdf"),
)

AAPL_CANDIDATE_PATHS = (
    PROJECT_ROOT / "_10-Q-Q3-2024-As-Filed.pdf",
    PROJECT_ROOT / "AAPL-10-Q-Q3-2024-As-Filed.pdf",
    Path("/workspace/next-role/opps/reducto/_10-Q-Q3-2024-As-Filed.pdf"),
    Path("/workspace/next-role/opps/reducto/AAPL-10-Q-Q3-2024-As-Filed.pdf"),
)


@dataclass(frozen=True)
class PipelineConfig:
    """Immutable runtime settings loaded from `.env` and environment variables."""

    reducto_api_key: str
    max_credits_per_run: Decimal
    amzn_pdf_path: Path
    aapl_pdf_path: Path
    cache_dir: Path = CACHE_DIR
    out_dir: Path = OUT_DIR
    fixtures_dir: Path = FIXTURES_DIR
    parse_model: str = DEFAULT_PARSE_MODEL
    bi_feed_visibility: BiFeedVisibility = "visible"

    @property
    def verified_parquet_path(self) -> Path:
        return self.out_dir / DEFAULT_PARQUET_FILENAME


def _resolve_pdf(env_var: str, candidates: tuple[Path, ...], label: str) -> Path:
    explicit = os.environ.get(env_var, "").strip()
    if explicit:
        p = Path(explicit).expanduser()
        if not p.is_absolute():
            p = (PROJECT_ROOT / p).resolve()
        if p.exists():
            return p
        raise FileNotFoundError(f"{label} PDF configured via {env_var} not found at: {p}")

    for candidate in candidates:
        if candidate.exists():
            return candidate.resolve()

    searched = ", ".join(str(c) for c in candidates)
    raise FileNotFoundError(f"Could not locate {label} PDF. Checked: {searched}")


def load_config(*, require_api_key: bool = True, load_env_file: bool = True) -> PipelineConfig:
    """Load configuration from `.env` (without overriding explicit shell env vars).

    Never logs or prints `REDUCTO_API_KEY`.
    """
    if load_env_file:
        env_path = PROJECT_ROOT / ".env"
        if env_path.exists():
            load_dotenv(dotenv_path=env_path, override=False)

    api_key = os.environ.get("REDUCTO_API_KEY", "").strip()
    if require_api_key and (not api_key or api_key == "your_reducto_api_key_here"):
        raise RuntimeError(
            "REDUCTO_API_KEY is missing or placeholder. Add a valid key to .env "
            "(see .env.example) before running live Reducto API calls."
        )

    raw_cap = os.environ.get("MAX_CREDITS_PER_RUN", "500").strip() or "500"
    max_credits = Decimal(raw_cap)
    if max_credits <= 0:
        raise ValueError(f"MAX_CREDITS_PER_RUN must be positive, got {max_credits}")

    amzn_pdf = _resolve_pdf("AMZN_PDF_PATH", AMZN_CANDIDATE_PATHS, "Amazon Q4 2024")
    aapl_pdf = _resolve_pdf("AAPL_PDF_PATH", AAPL_CANDIDATE_PATHS, "Apple FQ3 2024 10-Q")

    raw_vis = os.environ.get("BI_FEED_VISIBILITY", "visible").strip().lower() or "visible"
    if raw_vis not in ("visible", "hidden"):
        raise ValueError(f"BI_FEED_VISIBILITY must be 'visible' or 'hidden', got {raw_vis!r}")
    bi_vis: BiFeedVisibility = "hidden" if raw_vis == "hidden" else "visible"

    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    return PipelineConfig(
        reducto_api_key=api_key,
        max_credits_per_run=max_credits,
        amzn_pdf_path=amzn_pdf,
        aapl_pdf_path=aapl_pdf,
        bi_feed_visibility=bi_vis,
    )
