# Automated Carrier Operations KPI & Deviation Monitor

An end-to-end **Logistics & Operations Data Pipeline, Data Quality Gate, and Automated Reporting System** built with **Python**, **DuckDB/SQL**, **openpyxl**, **Streamlit**, and **GitHub Actions CI**.

It ingests multi-carrier European parcel shipment events, validates and quarantines defective records before aggregation, computes carrier/lane SLA and transit KPIs in DuckDB SQL, flags statistically significant outbound and inbound deviations against rolling 8-week baselines, and exports stakeholder-ready **Excel workbooks**, **Markdown/HTML weekly digests**, and an interactive **Streamlit Ops Explorer**.

---

## Visual Preview

### Streamlit Ops Explorer (`src/dashboard.py`)
![CarrierOps Monitor Streamlit Dashboard](docs/screenshots/dashboard_overview.png)

### Analytics & Weekly Trends
![Analytics and Weekly Trends](docs/screenshots/dashboard_analytics.png)

### Weekly HTML Executive Digest (`reports/weekly_ops_digest.html`)
![Weekly Carrier Operations HTML Digest](docs/screenshots/weekly_ops_digest.png)

---

## Architecture

```mermaid
flowchart LR
    GEN["Shipment Log Generator\n(scripts/generate_shipments.py)"] --> RAW["Raw CSV Logs\n(data/raw & data/sample)"]
    RAW --> DQ["Data Quality Gate\n(src/quality_checks.py)"]
    DQ -->|"Valid rows"| DB[("DuckDB Warehouse\nclean_shipments\nquarantine_records\nkpi_snapshots\ndeviation_alerts\ndq_scorecard")]
    DQ -->|"Invalid rows + reason"| DB
    DB --> KPI["SQL KPI & Deviation Engine\n(src/kpi_engine.py)"]
    KPI --> RPT["Automated Report Exporter\n(Excel + MD/HTML Digest)"]
    KPI --> UI["Streamlit Ops Explorer\n(src/dashboard.py)"]
```

---

## Quickstart

### 1. Environment Setup
```bash
uv venv --python 3.12 .venv
source .venv/bin/activate
uv pip install -e ".[dev]"
```

### 2. Generate Synthetic Dataset (24,000 Shipments, 12 Weeks)
```bash
python scripts/generate_shipments.py --output data/raw/shipments.csv
```
Or skip straight to the tracked sample CSV (`data/sample/shipments_sample.csv`, 2,400 rows).

### 3. Run the One-Command Pipeline
```bash
python -m src.cli --input data/raw/shipments.csv
```
Outputs generated:
- `data/raw/carrier_ops.duckdb` — DuckDB warehouse (`clean_shipments`, `quarantine_records`, `kpi_snapshots`, `deviation_alerts`, `dq_scorecard`)
- `reports/carrier_kpi_report.xlsx` — 4-tab formatted executive Excel workbook (`Executive Summary`, `Deviation Alerts`, `Carrier × Lane Breakdown`, `Claims & Quarantine Log`)
- `reports/weekly_ops_digest.md` — concise Slack/email-ready weekly summary
- `reports/weekly_ops_digest.html` — standalone styled HTML digest

### 4. Launch the Streamlit Ops Explorer
```bash
streamlit run src/dashboard.py
```

### 5. Run Linting & Tests
```bash
ruff check src scripts tests
pytest
```

---

## Data Quality Gate (`src/quality_checks.py`)

Every batch is validated before KPI calculation; failing rows are routed to `quarantine_records` with semicolon-joined `failure_reason` codes:

| Dimension | Rule | Failure Reason Code(s) |
| --- | --- | --- |
| **Completeness** | Required fields non-null / non-blank | `missing_shipment_id`, `missing_tracking_number`, `missing_carrier_code`, `missing_pallet_injected_at` |
| **Uniqueness** | First occurrence of `tracking_number` kept; duplicates quarantined | `duplicate_tracking` |
| **Temporal Consistency** | Parseable timestamps and `pallet_injected_at <= carrier_handed_over_at <= first_attempt_at <= delivered_at` | `timestamp_inversion` |
| **Domain Bounds** | `weight_kg > 0`, `promised_sla_days >= 1`, origin & destination in valid ISO countries | `invalid_weight`, `invalid_sla_days`, `unknown_country_code` |

---

## Deviation Detection Logic (`src/kpi_engine.py`)

Weekly KPIs (`otd_rate_pct`, `first_attempt_success_pct`, `avg_injection_lag_hours`, `avg_transit_days`, `p95_transit_days`) are computed in DuckDB SQL over completed deliveries (`parcel_status IN ('delivered', 'delayed') AND delivered_at IS NOT NULL`) so late deliveries are never excluded from SLA metrics. Door-to-door SLA and transit duration are measured from `pallet_injected_at` to `delivered_at`.

Each `(carrier_code, direction, lane)` in the latest week is compared against its prior **8-week rolling baseline**:

| Alert Type | Trigger Rule | Severity | Owner Routing |
| --- | --- | --- | --- |
| **SLA Breach** | `otd_rate_pct < 88.0%` | `CRITICAL` if `< 82.0%`, else `WARNING` | `Claims & Resolution` (if lost claim rate > 5%) else `Carrier Escalation` |
| **Transit Spike** | `avg_transit_days > mean + 2.0 * std` **and** `delta >= +0.75d` | `CRITICAL` if `z >= 3.0` or `delta >= 1.5d`, else `WARNING` | `Carrier Escalation` |
| **Injection Lag** | `avg_injection_lag_hours > 18.0h` | `CRITICAL` if `> 24.0h`, else `WARNING` | `Hub Injection Ops` (`outbound`) / `Integration/Tracking Check` (`inbound_return`) |

Thresholds live in [`src/config.py`](src/config.py).

---

## Sample Verified Run (`2026-12-21` vs `2026-12-14`)

- **Data Quality Scorecard:** `24,000` ingested → `23,400` clean, `600` quarantined (`120` each of `duplicate_tracking`, `missing_carrier_code`, `timestamp_inversion`, `invalid_weight`, `unknown_country_code`) — Completeness `99.50%`, Validity `98.50%`, Uniqueness `99.50%`.
- **Overall KPIs:** `1,965` shipments, `1,870` delivered, **OTD `94.22%`** (`-0.41 pp` WoW), First-Attempt `91.12%`, Avg Transit `2.74d`, P95 Transit `4.66d`, Avg Injection Lag `8.22h`, Lost Claims `32`.
- **Injected Scenarios Caught:**
  - `GLS_EURO` | `outbound` | `DE->IT` — `CRITICAL` SLA Breach (`0.00%` OTD) & Transit Spike (`5.32d` vs `3.15d` baseline)
  - `SWISS_POST` | `inbound_return` | `DE->CH` — `CRITICAL` Injection Lag (`28.39h`), SLA Breach (`0.00%` OTD), & Transit Spike (`5.27d` vs `2.75d` baseline)
  - `DHL_EU` | `inbound_return` | `DE->CH` — `CRITICAL` SLA Breach (`0.00%` OTD), `WARNING` Injection Lag (`23.27h`), & `WARNING` Transit Spike (`3.81d` vs `2.52d` baseline)
  - `SWISS_POST` | `inbound_return` | `DE->ES` — `CRITICAL` SLA Breach (`81.82%` OTD vs `96.43%` baseline)
  - `HUB_BER_02` weekend pallet-injection backlog surfaced in Excel `Executive Summary` and Streamlit Tab 1 (`30.03h` vs `6.71h` pre-backlog baseline across the 3-week backlog window; latest-week rolling 8-week view shows `30.08h` vs `12.46h`).

---

## Repository Structure

```text
├── .github/workflows/ci.yml        # ruff + pytest + end-to-end sample smoke test
├── .streamlit/config.toml          # Warm parchment/pine/terracotta UI theme
├── assets/hero_banner.jpg          # Panoramic dashboard hero illustration
├── scripts/generate_shipments.py   # Deterministic 24k-row multi-carrier generator
├── src/
│   ├── config.py                   # Schema, domain values, thresholds, file paths
│   ├── quality_checks.py           # Validation rules, quarantine & scorecard
│   ├── kpi_engine.py               # DuckDB SQL KPIs, rolling deviations, summaries
│   ├── report_exporter.py          # 4-tab Excel workbook + MD/HTML digests
│   ├── cli.py                      # One-command pipeline runner
│   └── dashboard.py                # Streamlit Ops Explorer UI
├── data/sample/                    # Tracked 2,400-row sample CSV for demo/CI
├── reports/                        # Generated Excel workbook + MD/HTML digests
├── docs/screenshots/               # Dashboard & HTML digest screenshots
└── tests/                          # Unit tests (59 passing)
```

## License

MIT — see [`LICENSE`](LICENSE).
