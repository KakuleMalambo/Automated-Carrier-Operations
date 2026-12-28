"""Unit tests for DuckDB SQL KPI engine and deviation detection."""

from __future__ import annotations

from datetime import date, datetime, timedelta

import duckdb
import pandas as pd
import pytest

from src.config import (
    OWNER_CARRIER_ESCALATION,
    OWNER_CLAIMS_RESOLUTION,
    OWNER_HUB_INJECTION_OPS,
    OWNER_INTEGRATION_CHECK,
    TABLE_CLEAN_SHIPMENTS,
    TABLE_DEVIATION_ALERTS,
    TABLE_KPI_SNAPSHOTS,
)
from src.kpi_engine import (
    compute_kpis,
    compute_overall_summary,
    detect_deviations,
    get_claims_log,
    get_hub_injection_summary,
)

CLEAN_COLUMNS = [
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
    "lane",
    "week_start",
]


def _make_shipment(
    idx: int,
    *,
    carrier_code: str = "DHL_EU",
    direction: str = "outbound",
    origin: str = "DE",
    destination: str = "IT",
    hub_code: str = "HUB_FRA_01",
    injected_at: datetime,
    lag_hours: float = 6.0,
    transit_days: float | None = 3.0,
    first_attempt_offset_hours: float | None = 0.0,
    promised_sla_days: int = 4,
    weight_kg: float = 2.5,
    parcel_status: str = "delivered",
    week_start: date | None = None,
) -> dict:
    handed_over = injected_at + timedelta(hours=lag_hours)
    if parcel_status == "delivered" and transit_days is not None:
        delivered_at = injected_at + timedelta(days=transit_days)
        if first_attempt_offset_hours is None:
            first_attempt_at = None
        else:
            first_attempt_at = delivered_at - timedelta(hours=first_attempt_offset_hours)
    else:
        delivered_at = None
        first_attempt_at = None

    ws = week_start or (injected_at.date() - timedelta(days=injected_at.weekday()))
    return {
        "shipment_id": f"SHP_{idx:05d}",
        "tracking_number": f"TRK_{idx:05d}",
        "carrier_code": carrier_code,
        "direction": direction,
        "origin_country": origin,
        "destination_country": destination,
        "hub_code": hub_code,
        "pallet_injected_at": injected_at,
        "carrier_handed_over_at": handed_over,
        "first_attempt_at": first_attempt_at,
        "delivered_at": delivered_at,
        "promised_sla_days": promised_sla_days,
        "weight_kg": weight_kg,
        "parcel_status": parcel_status,
        "lane": f"{origin}->{destination}",
        "week_start": ws,
    }


def _load_clean(conn: duckdb.DuckDBPyConnection, rows: list[dict]) -> None:
    if rows:
        df = pd.DataFrame(rows, columns=CLEAN_COLUMNS)
        conn.register("_tmp_clean", df)
        conn.execute(f"CREATE OR REPLACE TABLE {TABLE_CLEAN_SHIPMENTS} AS SELECT * FROM _tmp_clean")
        conn.unregister("_tmp_clean")
    else:
        conn.execute(
            f"""
            CREATE OR REPLACE TABLE {TABLE_CLEAN_SHIPMENTS} (
                shipment_id VARCHAR,
                tracking_number VARCHAR,
                carrier_code VARCHAR,
                direction VARCHAR,
                origin_country VARCHAR,
                destination_country VARCHAR,
                hub_code VARCHAR,
                pallet_injected_at TIMESTAMP,
                carrier_handed_over_at TIMESTAMP,
                first_attempt_at TIMESTAMP,
                delivered_at TIMESTAMP,
                promised_sla_days INTEGER,
                weight_kg DOUBLE,
                parcel_status VARCHAR,
                lane VARCHAR,
                week_start DATE
            )
            """
        )


def test_compute_kpis_exact_math() -> None:
    conn = duckdb.connect(":memory:")
    base_dt = datetime(2026, 10, 5, 8, 0, 0)  # Monday
    rows = [
        # 4 delivered: transit 2, 3, 4, 5 days (SLA=4 -> 3 on-time = 75.0%)
        # first attempt: rows 1, 2, 3 same day as delivery; row 4 attempt day before -> 75.0%
        _make_shipment(1, injected_at=base_dt, lag_hours=4.0, transit_days=2.0, promised_sla_days=4),
        _make_shipment(2, injected_at=base_dt, lag_hours=8.0, transit_days=3.0, promised_sla_days=4),
        _make_shipment(3, injected_at=base_dt, lag_hours=12.0, transit_days=4.0, promised_sla_days=4),
        _make_shipment(
            4,
            injected_at=base_dt,
            lag_hours=16.0,
            transit_days=5.0,
            first_attempt_offset_hours=24.0,
            promised_sla_days=4,
        ),
        # Non-delivered rows
        _make_shipment(5, injected_at=base_dt, lag_hours=10.0, parcel_status="in_transit"),
        _make_shipment(6, injected_at=base_dt, lag_hours=10.0, parcel_status="delayed"),
        _make_shipment(7, injected_at=base_dt, lag_hours=10.0, parcel_status="lost_claim"),
    ]
    _load_clean(conn, rows)

    kpi_df = compute_kpis(conn)
    assert len(kpi_df) == 1
    row = kpi_df.iloc[0]

    assert row["carrier_code"] == "DHL_EU"
    assert row["direction"] == "outbound"
    assert row["lane"] == "DE->IT"
    assert row["total_shipments"] == 7
    assert row["delivered_count"] == 4
    assert row["in_transit_count"] == 1
    assert row["delayed_count"] == 1
    assert row["lost_claim_count"] == 1
    assert row["otd_rate_pct"] == pytest.approx(75.0)
    assert row["first_attempt_success_pct"] == pytest.approx(75.0)
    assert row["avg_injection_lag_hours"] == pytest.approx(10.0)
    assert row["avg_transit_days"] == pytest.approx(3.5)
    # Linear quantile_cont([2, 3, 4, 5], 0.95) = 2 + 0.95 * 3 = 4.85
    assert row["p95_transit_days"] == pytest.approx(4.85)

    # Persisted table matches returned DataFrame columns and row count
    persisted = conn.execute(f"SELECT * FROM {TABLE_KPI_SNAPSHOTS}").fetchdf()
    assert len(persisted) == 1
    assert list(persisted.columns) == [
        "week_start",
        "carrier_code",
        "direction",
        "lane",
        "total_shipments",
        "delivered_count",
        "in_transit_count",
        "delayed_count",
        "lost_claim_count",
        "otd_rate_pct",
        "first_attempt_success_pct",
        "avg_injection_lag_hours",
        "avg_transit_days",
        "p95_transit_days",
    ]
    conn.close()


def test_compute_kpis_null_when_no_delivered_rows() -> None:
    conn = duckdb.connect(":memory:")
    base_dt = datetime(2026, 10, 5, 9, 0, 0)
    rows = [
        _make_shipment(1, injected_at=base_dt, lag_hours=5.0, parcel_status="in_transit"),
        _make_shipment(2, injected_at=base_dt, lag_hours=7.0, parcel_status="lost_claim"),
    ]
    _load_clean(conn, rows)
    kpi_df = compute_kpis(conn)
    row = kpi_df.iloc[0]

    assert row["delivered_count"] == 0
    assert pd.isna(row["otd_rate_pct"])
    assert pd.isna(row["first_attempt_success_pct"])
    assert pd.isna(row["avg_transit_days"])
    assert pd.isna(row["p95_transit_days"])
    assert row["avg_injection_lag_hours"] == pytest.approx(6.0)
    conn.close()


def test_detect_deviations_stable_lane_produces_no_alerts() -> None:
    conn = duckdb.connect(":memory:")
    start = datetime(2026, 10, 5, 9, 0, 0)
    rows = []
    idx = 1
    for w in range(9):
        wk_dt = start + timedelta(weeks=w)
        # Stable transit 2.3..2.7d, SLA 4d -> 100% OTD, lag 8h
        for j in range(5):
            rows.append(
                _make_shipment(
                    idx,
                    injected_at=wk_dt,
                    lag_hours=8.0,
                    transit_days=2.4 + 0.05 * ((w + j) % 4),
                    promised_sla_days=4,
                )
            )
            idx += 1
    _load_clean(conn, rows)
    compute_kpis(conn)
    alerts_df = detect_deviations(conn)

    assert alerts_df.empty
    persisted = conn.execute(f"SELECT * FROM {TABLE_DEVIATION_ALERTS}").fetchdf()
    assert persisted.empty
    conn.close()


def test_detect_deviations_sla_warning_and_critical_plus_claims_owner() -> None:
    conn = duckdb.connect(":memory:")
    wk_dt = datetime(2026, 12, 14, 9, 0, 0)
    rows = []
    idx = 1

    # Carrier 1: 17/20 on-time = 85.0% -> WARNING, Carrier Escalation
    for j in range(20):
        rows.append(
            _make_shipment(
                idx,
                carrier_code="DHL_EU",
                injected_at=wk_dt,
                lag_hours=6.0,
                transit_days=3.0 if j < 17 else 5.0,
                promised_sla_days=4,
            )
        )
        idx += 1

    # Carrier 2: 39/50 on-time = 78.0% -> CRITICAL, Carrier Escalation
    for j in range(50):
        rows.append(
            _make_shipment(
                idx,
                carrier_code="DPD_INT",
                injected_at=wk_dt,
                lag_hours=6.0,
                transit_days=3.0 if j < 39 else 5.0,
                promised_sla_days=4,
            )
        )
        idx += 1

    # Carrier 3: 7/9 delivered on-time (77.78% -> CRITICAL) + 1 lost_claim out of 10 (10% > 5%) -> Claims & Resolution
    for j in range(9):
        rows.append(
            _make_shipment(
                idx,
                carrier_code="GLS_EURO",
                injected_at=wk_dt,
                lag_hours=6.0,
                transit_days=3.0 if j < 7 else 5.0,
                promised_sla_days=4,
            )
        )
        idx += 1
    rows.append(
        _make_shipment(
            idx,
            carrier_code="GLS_EURO",
            injected_at=wk_dt,
            lag_hours=6.0,
            parcel_status="lost_claim",
            promised_sla_days=4,
        )
    )

    _load_clean(conn, rows)
    compute_kpis(conn)
    alerts_df = detect_deviations(conn)

    sla_alerts = alerts_df[alerts_df["alert_type"] == "SLA Breach"].set_index("carrier_code")
    assert len(sla_alerts) == 3

    assert sla_alerts.loc["DHL_EU", "severity"] == "WARNING"
    assert sla_alerts.loc["DHL_EU", "current_value"] == pytest.approx(85.0)
    assert sla_alerts.loc["DHL_EU", "owner_category"] == OWNER_CARRIER_ESCALATION

    assert sla_alerts.loc["DPD_INT", "severity"] == "CRITICAL"
    assert sla_alerts.loc["DPD_INT", "current_value"] == pytest.approx(78.0)
    assert sla_alerts.loc["DPD_INT", "owner_category"] == OWNER_CARRIER_ESCALATION

    assert sla_alerts.loc["GLS_EURO", "severity"] == "CRITICAL"
    assert sla_alerts.loc["GLS_EURO", "current_value"] == pytest.approx(77.78)
    assert sla_alerts.loc["GLS_EURO", "owner_category"] == OWNER_CLAIMS_RESOLUTION
    conn.close()


def test_detect_deviations_transit_spike_requires_both_zscore_and_min_delta() -> None:
    conn = duckdb.connect(":memory:")
    start = datetime(2026, 10, 5, 9, 0, 0)
    rows = []
    idx = 1

    # Lane A (GLS_EURO DE->IT): 8 baseline weeks alternating 2.3/2.5 (mean=2.4, std~0.11)
    # Latest week jumps to 4.6 -> z >> 2 AND delta=2.2 >= 0.75 -> CRITICAL Transit Spike
    # Lane B (DHL_EU DE->FR): 8 baseline weeks tightly 2.00/2.02 (mean=2.01, std~0.01)
    # Latest week is 2.30 -> z >> 2 BUT delta=0.29 < 0.75 -> NO Transit Spike
    # Lane C (DPD_INT DE->ES): 8 baseline weeks high variance 2.0/3.0 (mean=2.5, std~0.53)
    # Latest week is 3.4 -> delta=0.9 >= 0.75 BUT z ~ 1.68 < 2.0 -> NO Transit Spike
    # Lane D (POSTNORD DE->SE): 8 baseline weeks alternating 2.3/2.5 (mean=2.4, std~0.11)
    # Latest week jumps to 3.2 -> delta=0.80 (>=0.75, <1.5) and z ~ 7.5 -> CRITICAL (z >= 3.0)
    # Lane E (CORREOS_EXP DE->ES): 8 baseline weeks 2.0..3.0 (mean=2.5, std~0.38)
    # Latest week is 3.4 -> delta=0.90 (<1.5), z=(3.4-2.5)/0.38=2.37 (2<=z<3) -> WARNING
    baseline_a = [2.3, 2.5, 2.3, 2.5, 2.3, 2.5, 2.3, 2.5]
    baseline_b = [2.00, 2.02, 2.00, 2.02, 2.00, 2.02, 2.00, 2.02]
    baseline_c = [2.0, 3.0, 2.0, 3.0, 2.0, 3.0, 2.0, 3.0]
    baseline_e = [2.0, 3.0, 2.2, 2.8, 2.1, 2.9, 2.3, 2.7]

    for w in range(8):
        wk_dt = start + timedelta(weeks=w)
        rows.append(
            _make_shipment(
                idx, carrier_code="GLS_EURO", destination="IT",
                injected_at=wk_dt, transit_days=baseline_a[w], promised_sla_days=6,
            )
        )
        idx += 1
        rows.append(
            _make_shipment(
                idx, carrier_code="DHL_EU", destination="FR",
                injected_at=wk_dt, transit_days=baseline_b[w], promised_sla_days=6,
            )
        )
        idx += 1
        rows.append(
            _make_shipment(
                idx, carrier_code="DPD_INT", destination="ES",
                injected_at=wk_dt, transit_days=baseline_c[w], promised_sla_days=6,
            )
        )
        idx += 1
        rows.append(
            _make_shipment(
                idx, carrier_code="CORREOS_EXP", destination="ES",
                injected_at=wk_dt, transit_days=baseline_e[w], promised_sla_days=6,
            )
        )
        idx += 1

    latest_dt = start + timedelta(weeks=8)
    rows.append(
        _make_shipment(
            idx, carrier_code="GLS_EURO", destination="IT",
            injected_at=latest_dt, transit_days=4.6, promised_sla_days=6,
        )
    )
    idx += 1
    rows.append(
        _make_shipment(
            idx, carrier_code="DHL_EU", destination="FR",
            injected_at=latest_dt, transit_days=2.3, promised_sla_days=6,
        )
    )
    idx += 1
    rows.append(
        _make_shipment(
            idx, carrier_code="DPD_INT", destination="ES",
            injected_at=latest_dt, transit_days=3.4, promised_sla_days=6,
        )
    )
    idx += 1
    rows.append(
        _make_shipment(
            idx, carrier_code="CORREOS_EXP", destination="ES",
            injected_at=latest_dt, transit_days=3.4, promised_sla_days=6,
        )
    )

    _load_clean(conn, rows)
    compute_kpis(conn)
    alerts_df = detect_deviations(conn)

    transit_alerts = alerts_df[alerts_df["alert_type"] == "Transit Spike"].set_index("carrier_code")
    assert set(transit_alerts.index) == {"GLS_EURO", "CORREOS_EXP"}
    assert transit_alerts.loc["GLS_EURO", "severity"] == "CRITICAL"
    assert transit_alerts.loc["GLS_EURO", "delta_value"] == pytest.approx(2.2)
    assert transit_alerts.loc["GLS_EURO", "owner_category"] == OWNER_CARRIER_ESCALATION

    assert transit_alerts.loc["CORREOS_EXP", "severity"] == "WARNING"
    assert transit_alerts.loc["CORREOS_EXP", "delta_value"] == pytest.approx(0.9)
    conn.close()


def test_detect_deviations_injection_lag_and_owners() -> None:
    conn = duckdb.connect(":memory:")
    wk_dt = datetime(2026, 12, 14, 9, 0, 0)
    rows = [
        # Outbound lag 20h -> WARNING, Hub Injection Ops
        _make_shipment(
            1, carrier_code="DHL_EU", direction="outbound", destination="NL",
            injected_at=wk_dt, lag_hours=20.0, transit_days=1.5, promised_sla_days=3,
        ),
        # Inbound return lag 26h -> CRITICAL, Integration/Tracking Check
        _make_shipment(
            2, carrier_code="SWISS_POST", direction="inbound_return", destination="CH",
            injected_at=wk_dt, lag_hours=26.0, transit_days=2.0, promised_sla_days=4,
        ),
        # Outbound lag 18h (not strictly > 18) -> no alert
        _make_shipment(
            3, carrier_code="DPD_INT", direction="outbound", destination="PL",
            injected_at=wk_dt, lag_hours=18.0, transit_days=2.0, promised_sla_days=4,
        ),
    ]
    _load_clean(conn, rows)
    compute_kpis(conn)
    alerts_df = detect_deviations(conn)

    lag_alerts = alerts_df[alerts_df["alert_type"] == "Injection Lag"].set_index("carrier_code")
    assert set(lag_alerts.index) == {"DHL_EU", "SWISS_POST"}

    assert lag_alerts.loc["DHL_EU", "severity"] == "WARNING"
    assert lag_alerts.loc["DHL_EU", "owner_category"] == OWNER_HUB_INJECTION_OPS
    assert lag_alerts.loc["DHL_EU", "delta_value"] == pytest.approx(2.0)

    assert lag_alerts.loc["SWISS_POST", "severity"] == "CRITICAL"
    assert lag_alerts.loc["SWISS_POST", "owner_category"] == OWNER_INTEGRATION_CHECK
    assert lag_alerts.loc["SWISS_POST", "delta_value"] == pytest.approx(2.0)
    conn.close()


def test_compute_overall_summary_deltas() -> None:
    conn = duckdb.connect(":memory:")
    wk1 = datetime(2026, 12, 7, 9, 0, 0)
    wk2 = datetime(2026, 12, 14, 9, 0, 0)
    rows = [
        # Week 1: 100% OTD, avg transit 2.0, avg lag 10.0
        _make_shipment(1, injected_at=wk1, lag_hours=10.0, transit_days=2.0, promised_sla_days=4),
        _make_shipment(2, injected_at=wk1, lag_hours=10.0, transit_days=2.0, promised_sla_days=4),
        # Week 2: 1/2 on-time = 50% OTD (-50pp), avg transit 4.0 (+2.0), avg lag 20.0 (+10.0)
        # Triggers SLA Breach (CRITICAL) and Injection Lag (WARNING)
        _make_shipment(3, injected_at=wk2, lag_hours=20.0, transit_days=3.0, promised_sla_days=4),
        _make_shipment(4, injected_at=wk2, lag_hours=20.0, transit_days=5.0, promised_sla_days=4),
        _make_shipment(5, injected_at=wk2, lag_hours=20.0, parcel_status="lost_claim"),
    ]
    _load_clean(conn, rows)
    compute_kpis(conn)
    detect_deviations(conn)
    summary = compute_overall_summary(conn)

    assert summary["latest_week"] == "2026-12-14"
    assert summary["previous_week"] == "2026-12-07"
    assert summary["total_shipments"] == 3
    assert summary["delivered_count"] == 2
    assert summary["lost_claim_count"] == 1
    assert summary["total_shipments_all_weeks"] == 5
    assert summary["otd_rate_pct"] == pytest.approx(50.0)
    assert summary["otd_delta_pp"] == pytest.approx(-50.0)
    assert summary["avg_transit_days"] == pytest.approx(4.0)
    assert summary["transit_delta_days"] == pytest.approx(2.0)
    assert summary["avg_injection_lag_hours"] == pytest.approx(20.0)
    assert summary["lag_delta_hours"] == pytest.approx(10.0)
    assert summary["active_alert_count"] == 2
    assert summary["critical_alert_count"] == 1
    conn.close()


def test_get_claims_log_and_hub_injection_summary() -> None:
    conn = duckdb.connect(":memory:")
    wk1_mon = datetime(2026, 12, 7, 9, 0, 0)
    wk1_sat = datetime(2026, 12, 12, 9, 0, 0)
    wk2_mon = datetime(2026, 12, 14, 9, 0, 0)
    wk2_sun = datetime(2026, 12, 20, 9, 0, 0)

    rows = [
        _make_shipment(1, hub_code="HUB_BER_02", injected_at=wk1_mon, lag_hours=6.0),
        _make_shipment(2, hub_code="HUB_BER_02", injected_at=wk1_sat, lag_hours=10.0),
        _make_shipment(3, hub_code="HUB_BER_02", injected_at=wk2_mon, lag_hours=8.0, parcel_status="lost_claim"),
        _make_shipment(4, hub_code="HUB_BER_02", injected_at=wk2_sun, lag_hours=28.0, parcel_status="lost_claim"),
    ]
    _load_clean(conn, rows)

    claims_df = get_claims_log(conn)
    assert len(claims_df) == 2
    assert set(claims_df["parcel_status"]) == {"lost_claim"}
    # Ordered newest first
    assert list(claims_df["shipment_id"]) == ["SHP_00004", "SHP_00003"]

    hub_df = get_hub_injection_summary(conn).set_index(["hub_code", "is_weekend"])
    assert hub_df.loc[("HUB_BER_02", False), "latest_avg_lag_hours"] == pytest.approx(8.0)
    assert hub_df.loc[("HUB_BER_02", False), "baseline_avg_lag_hours"] == pytest.approx(6.0)
    assert hub_df.loc[("HUB_BER_02", False), "lag_delta_hours"] == pytest.approx(2.0)

    assert hub_df.loc[("HUB_BER_02", True), "latest_avg_lag_hours"] == pytest.approx(28.0)
    assert hub_df.loc[("HUB_BER_02", True), "baseline_avg_lag_hours"] == pytest.approx(10.0)
    assert hub_df.loc[("HUB_BER_02", True), "lag_delta_hours"] == pytest.approx(18.0)
    conn.close()


def test_empty_clean_shipments_handled_gracefully() -> None:
    conn = duckdb.connect(":memory:")
    _load_clean(conn, [])

    kpi_df = compute_kpis(conn)
    alerts_df = detect_deviations(conn)
    summary = compute_overall_summary(conn)
    claims_df = get_claims_log(conn)
    hub_df = get_hub_injection_summary(conn)

    assert kpi_df.empty
    assert alerts_df.empty
    assert claims_df.empty
    assert hub_df.empty
    assert summary["latest_week"] is None
    assert summary["previous_week"] is None
    assert summary["total_shipments"] == 0
    assert summary["total_shipments_all_weeks"] == 0
    assert summary["otd_rate_pct"] == 0.0
    assert summary["otd_delta_pp"] is None
    assert summary["transit_delta_days"] is None
    assert summary["lag_delta_hours"] is None
    assert summary["active_alert_count"] == 0
    assert summary["critical_alert_count"] == 0
    conn.close()


def test_delayed_shipments_with_delivered_at_count_in_kpis() -> None:
    """Late deliveries marked 'delayed' with delivered_at populated must not be excluded."""
    conn = duckdb.connect(":memory:")
    base_dt = datetime(2026, 10, 5, 8, 0, 0)
    delayed_row = _make_shipment(
        2,
        injected_at=base_dt,
        lag_hours=6.0,
        transit_days=None,
        promised_sla_days=4,
        parcel_status="delayed",
    )
    delayed_row["delivered_at"] = base_dt + timedelta(days=6.0)
    delayed_row["first_attempt_at"] = base_dt + timedelta(days=6.0)

    rows = [
        _make_shipment(1, injected_at=base_dt, lag_hours=6.0, transit_days=2.0, promised_sla_days=4),
        delayed_row,
    ]
    _load_clean(conn, rows)

    kpi_df = compute_kpis(conn)
    row = kpi_df.iloc[0]
    assert row["delivered_count"] == 2
    assert row["delayed_count"] == 1
    assert row["otd_rate_pct"] == pytest.approx(50.0)
    assert row["avg_transit_days"] == pytest.approx(4.0)

    summary = compute_overall_summary(conn)
    assert summary["delivered_count"] == 2
    assert summary["otd_rate_pct"] == pytest.approx(50.0)
    assert summary["avg_transit_days"] == pytest.approx(4.0)
    conn.close()


def test_deltas_avoid_double_rounding() -> None:
    """WoW and hub lag deltas must be computed from unrounded aggregates."""
    conn = duckdb.connect(":memory:")
    wk1 = datetime(2026, 12, 7, 9, 0, 0)
    wk2 = datetime(2026, 12, 14, 9, 0, 0)
    # Previous week: 1/3 on-time = 33.3333%, avg transit = 4.004d, avg lag = 6.004h
    # Latest week:   2/3 on-time = 66.6667%, avg transit = 3.016d, avg lag = 6.016h
    # Rounding first would yield OTD +33.34, transit -0.98, lag +0.02 instead of +33.33, -0.99, +0.01.
    rows = [
        _make_shipment(1, hub_code="HUB_BER_01", injected_at=wk1, lag_hours=6.004, transit_days=2.004, promised_sla_days=3),
        _make_shipment(2, hub_code="HUB_BER_01", injected_at=wk1, lag_hours=6.004, transit_days=5.004, promised_sla_days=3),
        _make_shipment(3, hub_code="HUB_BER_01", injected_at=wk1, lag_hours=6.004, transit_days=5.004, promised_sla_days=3),
        _make_shipment(4, hub_code="HUB_BER_01", injected_at=wk2, lag_hours=6.016, transit_days=2.016, promised_sla_days=3),
        _make_shipment(5, hub_code="HUB_BER_01", injected_at=wk2, lag_hours=6.016, transit_days=2.016, promised_sla_days=3),
        _make_shipment(6, hub_code="HUB_BER_01", injected_at=wk2, lag_hours=6.016, transit_days=5.016, promised_sla_days=3),
    ]
    _load_clean(conn, rows)
    compute_kpis(conn)
    detect_deviations(conn)

    summary = compute_overall_summary(conn)
    assert summary["otd_rate_pct"] == pytest.approx(66.67)
    # Unrounded: 66.6666... - 33.3333... = 33.3333... -> 33.33 (not 66.67 - 33.33 = 33.34)
    assert summary["otd_delta_pp"] == pytest.approx(33.33)
    # Unrounded: 3.016 - 4.004 = -0.988 -> -0.99 (not 3.02 - 4.00 = -0.98)
    assert summary["transit_delta_days"] == pytest.approx(-0.99)
    # Unrounded: 6.016 - 6.004 = 0.012 -> 0.01 (not 6.02 - 6.00 = 0.02)
    assert summary["lag_delta_hours"] == pytest.approx(0.01)

    hub_df = get_hub_injection_summary(conn).set_index(["hub_code", "is_weekend"])
    assert hub_df.loc[("HUB_BER_01", False), "latest_avg_lag_hours"] == pytest.approx(6.02)
    assert hub_df.loc[("HUB_BER_01", False), "baseline_avg_lag_hours"] == pytest.approx(6.00)
    assert hub_df.loc[("HUB_BER_01", False), "lag_delta_hours"] == pytest.approx(0.01)
    conn.close()
