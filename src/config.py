"""Central configuration: paths, schema definitions, domain values, and alert thresholds."""

from __future__ import annotations

from pathlib import Path

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
PROJECT_ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = PROJECT_ROOT / "data"
RAW_DATA_DIR = DATA_DIR / "raw"
SAMPLE_DATA_DIR = DATA_DIR / "sample"
REPORTS_DIR = PROJECT_ROOT / "reports"
DOCS_DIR = PROJECT_ROOT / "docs"
SCREENSHOTS_DIR = DOCS_DIR / "screenshots"

DEFAULT_RAW_CSV = RAW_DATA_DIR / "shipments.csv"
DEFAULT_SAMPLE_CSV = SAMPLE_DATA_DIR / "shipments_sample.csv"
DEFAULT_DB_PATH = RAW_DATA_DIR / "carrier_ops.duckdb"
DEFAULT_EXCEL_REPORT = REPORTS_DIR / "carrier_kpi_report.xlsx"
DEFAULT_DIGEST_MD = REPORTS_DIR / "weekly_ops_digest.md"
DEFAULT_DIGEST_HTML = REPORTS_DIR / "weekly_ops_digest.html"

# ---------------------------------------------------------------------------
# Dataset schema & valid domain values
# ---------------------------------------------------------------------------
REQUIRED_COLUMNS: tuple[str, ...] = (
    "shipment_id",
    "tracking_number",
    "carrier_code",
    "direction",
    "origin_country",
    "destination_country",
    "hub_code",
    "pallet_injected_at",
    "carrier_handed_over_at",
    "first_attempt_at",
    "delivered_at",
    "promised_sla_days",
    "weight_kg",
    "parcel_status",
)

NON_NULL_REQUIRED_FIELDS: tuple[str, ...] = (
    "shipment_id",
    "tracking_number",
    "carrier_code",
    "pallet_injected_at",
)

CARRIERS: tuple[str, ...] = (
    "DHL_EU",
    "DPD_INT",
    "GLS_EURO",
    "POSTNORD",
    "CORREOS_EXP",
    "SWISS_POST",
)

LANES: tuple[tuple[str, str], ...] = (
    ("DE", "IT"),
    ("DE", "CH"),
    ("DE", "SE"),
    ("DE", "ES"),
    ("DE", "PL"),
    ("DE", "FR"),
    ("DE", "NL"),
    ("DE", "GB"),
)

VALID_COUNTRIES: frozenset[str] = frozenset(
    {origin for origin, _ in LANES} | {dest for _, dest in LANES}
)

DIRECTIONS: tuple[str, ...] = ("outbound", "inbound_return")

PARCEL_STATUSES: tuple[str, ...] = ("delivered", "in_transit", "delayed", "lost_claim")

HUB_CODES: tuple[str, ...] = ("HUB_BER_01", "HUB_BER_02", "HUB_FRA_01", "HUB_MUC_01")

# Default baseline SLA days per destination country
LANE_BASE_SLA_DAYS: dict[str, int] = {
    "NL": 2,
    "PL": 3,
    "FR": 3,
    "CH": 3,
    "IT": 4,
    "SE": 4,
    "ES": 5,
    "GB": 5,
}

# ---------------------------------------------------------------------------
# DuckDB table names
# ---------------------------------------------------------------------------
TABLE_CLEAN_SHIPMENTS = "clean_shipments"
TABLE_QUARANTINE_RECORDS = "quarantine_records"
TABLE_KPI_SNAPSHOTS = "kpi_snapshots"
TABLE_DEVIATION_ALERTS = "deviation_alerts"
TABLE_DQ_SCORECARD = "dq_scorecard"

# ---------------------------------------------------------------------------
# Deviation detection thresholds
# ---------------------------------------------------------------------------
BASELINE_ROLLING_WEEKS: int = 8
OTD_WARNING_THRESHOLD_PCT: float = 88.0
OTD_CRITICAL_THRESHOLD_PCT: float = 82.0
TRANSIT_ZSCORE_THRESHOLD: float = 2.0
TRANSIT_MIN_DELTA_DAYS: float = 0.75
INJECTION_LAG_THRESHOLD_HOURS: float = 18.0
INJECTION_LAG_CRITICAL_HOURS: float = 24.0

# ---------------------------------------------------------------------------
# Owner routing categories
# ---------------------------------------------------------------------------
OWNER_CARRIER_ESCALATION = "Carrier Escalation"
OWNER_HUB_INJECTION_OPS = "Hub Injection Ops"
OWNER_CLAIMS_RESOLUTION = "Claims & Resolution"
OWNER_INTEGRATION_CHECK = "Integration/Tracking Check"

# ---------------------------------------------------------------------------
# Data simulation defaults
# ---------------------------------------------------------------------------
DEFAULT_SEED: int = 42
DEFAULT_NUM_SHIPMENTS: int = 24_000
DEFAULT_NUM_WEEKS: int = 12
DEFAULT_SAMPLE_SHIPMENTS: int = 2_400
DEFAULT_START_DATE: str = "2026-10-05"  # Monday
