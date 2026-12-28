"""DuckDB SQL KPI engine and rolling-baseline deviation detection.

Door-to-door SLA attainment (OTD) and transit-time KPIs are measured from
``pallet_injected_at`` to ``delivered_at`` (end-to-end customer promise).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import duckdb
import pandas as pd

from src.config import (
    BASELINE_ROLLING_WEEKS,
    DEFAULT_DB_PATH,
    INJECTION_LAG_CRITICAL_HOURS,
    INJECTION_LAG_THRESHOLD_HOURS,
    OTD_CRITICAL_THRESHOLD_PCT,
    OTD_WARNING_THRESHOLD_PCT,
    OWNER_CARRIER_ESCALATION,
    OWNER_CLAIMS_RESOLUTION,
    OWNER_HUB_INJECTION_OPS,
    OWNER_INTEGRATION_CHECK,
    TABLE_CLEAN_SHIPMENTS,
    TABLE_DEVIATION_ALERTS,
    TABLE_KPI_SNAPSHOTS,
    TRANSIT_MIN_DELTA_DAYS,
    TRANSIT_ZSCORE_THRESHOLD,
)


def _sql_str(value: str) -> str:
    """Return a single-quoted SQL string literal with internal quotes escaped."""
    return "'" + value.replace("'", "''") + "'"


def _table_exists(conn: duckdb.DuckDBPyConnection, table_name: str) -> bool:
    """Check whether a base table or view exists in the current DuckDB database."""
    result = conn.execute(
        """
        SELECT COUNT(*)
        FROM information_schema.tables
        WHERE table_name = ?
        """,
        [table_name],
    ).fetchone()
    return bool(result and result[0] > 0)


def compute_kpis(conn: duckdb.DuckDBPyConnection) -> pd.DataFrame:
    """Compute weekly carrier/direction/lane KPIs in DuckDB SQL and persist snapshots.

    Door-to-door SLA attainment and transit duration are measured from
    ``pallet_injected_at`` to ``delivered_at``.
    """
    query = f"""
        CREATE OR REPLACE TABLE {TABLE_KPI_SNAPSHOTS} AS
        SELECT
            CAST(week_start AS DATE) AS week_start,
            CAST(carrier_code AS VARCHAR) AS carrier_code,
            CAST(direction AS VARCHAR) AS direction,
            CAST(lane AS VARCHAR) AS lane,
            COUNT(*)::BIGINT AS total_shipments,
            COUNT(*) FILTER (
                WHERE parcel_status IN ('delivered', 'delayed') AND delivered_at IS NOT NULL
            )::BIGINT AS delivered_count,
            COUNT(*) FILTER (
                WHERE parcel_status = 'in_transit'
            )::BIGINT AS in_transit_count,
            COUNT(*) FILTER (
                WHERE parcel_status = 'delayed'
            )::BIGINT AS delayed_count,
            COUNT(*) FILTER (
                WHERE parcel_status = 'lost_claim'
            )::BIGINT AS lost_claim_count,
            ROUND(
                100.0 * COUNT(*) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                      AND (
                          epoch(CAST(delivered_at AS TIMESTAMP))
                          - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                      ) / 86400.0 <= promised_sla_days
                ) / NULLIF(
                    COUNT(*) FILTER (
                        WHERE parcel_status IN ('delivered', 'delayed')
                          AND delivered_at IS NOT NULL
                    ),
                    0
                ),
                2
            )::DOUBLE AS otd_rate_pct,
            ROUND(
                100.0 * COUNT(*) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                      AND first_attempt_at IS NOT NULL
                      AND CAST(first_attempt_at AS DATE) = CAST(delivered_at AS DATE)
                ) / NULLIF(
                    COUNT(*) FILTER (
                        WHERE parcel_status IN ('delivered', 'delayed')
                          AND delivered_at IS NOT NULL
                    ),
                    0
                ),
                2
            )::DOUBLE AS first_attempt_success_pct,
            ROUND(
                AVG(
                    (
                        epoch(CAST(carrier_handed_over_at AS TIMESTAMP))
                        - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                    ) / 3600.0
                ) FILTER (
                    WHERE carrier_handed_over_at IS NOT NULL
                      AND pallet_injected_at IS NOT NULL
                ),
                2
            )::DOUBLE AS avg_injection_lag_hours,
            ROUND(
                AVG(
                    (
                        epoch(CAST(delivered_at AS TIMESTAMP))
                        - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                    ) / 86400.0
                ) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                ),
                2
            )::DOUBLE AS avg_transit_days,
            ROUND(
                QUANTILE_CONT(
                    (
                        epoch(CAST(delivered_at AS TIMESTAMP))
                        - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                    ) / 86400.0,
                    0.95
                ) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                ),
                2
            )::DOUBLE AS p95_transit_days
        FROM {TABLE_CLEAN_SHIPMENTS}
        GROUP BY
            CAST(week_start AS DATE),
            CAST(carrier_code AS VARCHAR),
            CAST(direction AS VARCHAR),
            CAST(lane AS VARCHAR)
        ORDER BY week_start, carrier_code, direction, lane
    """
    conn.execute(query)
    return conn.execute(
        f"""
        SELECT *
        FROM {TABLE_KPI_SNAPSHOTS}
        ORDER BY week_start, carrier_code, direction, lane
        """
    ).fetchdf()


def detect_deviations(conn: duckdb.DuckDBPyConnection) -> pd.DataFrame:
    """Detect latest-week carrier/lane deviations against prior rolling baseline weeks."""
    baseline_days = BASELINE_ROLLING_WEEKS * 7
    owner_carrier = _sql_str(OWNER_CARRIER_ESCALATION)
    owner_claims = _sql_str(OWNER_CLAIMS_RESOLUTION)
    owner_hub = _sql_str(OWNER_HUB_INJECTION_OPS)
    owner_integration = _sql_str(OWNER_INTEGRATION_CHECK)

    query = f"""
        CREATE OR REPLACE TABLE {TABLE_DEVIATION_ALERTS} AS
        WITH latest_week AS (
            SELECT MAX(week_start) AS max_week
            FROM {TABLE_KPI_SNAPSHOTS}
        ),
        current_wk AS (
            SELECT k.*
            FROM {TABLE_KPI_SNAPSHOTS} k
            CROSS JOIN latest_week lw
            WHERE lw.max_week IS NOT NULL
              AND k.week_start = lw.max_week
        ),
        baseline_rows AS (
            SELECT
                k.carrier_code,
                k.direction,
                k.lane,
                k.otd_rate_pct,
                k.avg_transit_days,
                k.avg_injection_lag_hours
            FROM {TABLE_KPI_SNAPSHOTS} k
            CROSS JOIN latest_week lw
            WHERE lw.max_week IS NOT NULL
              AND k.week_start < lw.max_week
              AND k.week_start >= lw.max_week - CAST({baseline_days} AS INTEGER)
        ),
        baseline AS (
            SELECT
                carrier_code,
                direction,
                lane,
                AVG(otd_rate_pct)::DOUBLE AS baseline_otd_mean,
                STDDEV_SAMP(otd_rate_pct)::DOUBLE AS baseline_otd_std,
                COUNT(avg_transit_days)::BIGINT AS baseline_transit_weeks,
                AVG(avg_transit_days)::DOUBLE AS baseline_transit_mean,
                STDDEV_SAMP(avg_transit_days)::DOUBLE AS baseline_transit_std,
                AVG(avg_injection_lag_hours)::DOUBLE AS baseline_lag_mean,
                STDDEV_SAMP(avg_injection_lag_hours)::DOUBLE AS baseline_lag_std
            FROM baseline_rows
            GROUP BY carrier_code, direction, lane
        ),
        joined AS (
            SELECT
                c.*,
                b.baseline_otd_mean,
                b.baseline_otd_std,
                COALESCE(b.baseline_transit_weeks, 0) AS baseline_transit_weeks,
                b.baseline_transit_mean,
                b.baseline_transit_std,
                b.baseline_lag_mean,
                b.baseline_lag_std
            FROM current_wk c
            LEFT JOIN baseline b
                ON c.carrier_code = b.carrier_code
               AND c.direction = b.direction
               AND c.lane = b.lane
        ),
        sla_alerts AS (
            SELECT
                week_start,
                carrier_code,
                direction,
                lane,
                'SLA Breach'::VARCHAR AS alert_type,
                CASE
                    WHEN otd_rate_pct < {OTD_CRITICAL_THRESHOLD_PCT} THEN 'CRITICAL'
                    ELSE 'WARNING'
                END::VARCHAR AS severity,
                'otd_rate_pct'::VARCHAR AS metric_name,
                ROUND(otd_rate_pct, 2)::DOUBLE AS current_value,
                ROUND(baseline_otd_mean, 2)::DOUBLE AS baseline_mean,
                ROUND(baseline_otd_std, 2)::DOUBLE AS baseline_std,
                CASE
                    WHEN otd_rate_pct < {OTD_CRITICAL_THRESHOLD_PCT}
                        THEN {OTD_CRITICAL_THRESHOLD_PCT}
                    ELSE {OTD_WARNING_THRESHOLD_PCT}
                END::DOUBLE AS threshold_value,
                ROUND(
                    otd_rate_pct - COALESCE(
                        baseline_otd_mean,
                        CASE
                            WHEN otd_rate_pct < {OTD_CRITICAL_THRESHOLD_PCT}
                                THEN {OTD_CRITICAL_THRESHOLD_PCT}
                            ELSE {OTD_WARNING_THRESHOLD_PCT}
                        END
                    ),
                    2
                )::DOUBLE AS delta_value,
                CASE
                    WHEN total_shipments > 0
                     AND (lost_claim_count * 1.0 / total_shipments) > 0.05
                        THEN {owner_claims}
                    ELSE {owner_carrier}
                END::VARCHAR AS owner_category,
                (
                    CASE
                        WHEN total_shipments > 0
                         AND (lost_claim_count * 1.0 / total_shipments) > 0.05
                            THEN 'Open claims review with '
                        ELSE 'Escalate SLA breach to '
                    END
                    || carrier_code || ' on ' || lane || ' (' || direction || '): OTD is '
                    || printf('%.2f%%', otd_rate_pct)
                    || CASE
                        WHEN baseline_otd_mean IS NOT NULL
                            THEN ' vs ' || printf('%.2f%%', baseline_otd_mean) || ' baseline.'
                        ELSE ' below ' || printf('%.1f%%',
                            CASE
                                WHEN otd_rate_pct < {OTD_CRITICAL_THRESHOLD_PCT}
                                    THEN {OTD_CRITICAL_THRESHOLD_PCT}
                                ELSE {OTD_WARNING_THRESHOLD_PCT}
                            END
                        ) || ' SLA target.'
                    END
                )::VARCHAR AS recommended_action
            FROM joined
            WHERE delivered_count >= 1
              AND otd_rate_pct IS NOT NULL
              AND otd_rate_pct < {OTD_WARNING_THRESHOLD_PCT}
        ),
        transit_alerts AS (
            SELECT
                week_start,
                carrier_code,
                direction,
                lane,
                'Transit Spike'::VARCHAR AS alert_type,
                CASE
                    WHEN (
                        (avg_transit_days - baseline_transit_mean)
                        / GREATEST(baseline_transit_std, 0.01)
                    ) >= 3.0
                    OR (avg_transit_days - baseline_transit_mean) >= 1.5
                        THEN 'CRITICAL'
                    ELSE 'WARNING'
                END::VARCHAR AS severity,
                'avg_transit_days'::VARCHAR AS metric_name,
                ROUND(avg_transit_days, 2)::DOUBLE AS current_value,
                ROUND(baseline_transit_mean, 2)::DOUBLE AS baseline_mean,
                ROUND(baseline_transit_std, 2)::DOUBLE AS baseline_std,
                ROUND(
                    baseline_transit_mean
                    + {TRANSIT_ZSCORE_THRESHOLD} * GREATEST(baseline_transit_std, 0.01),
                    2
                )::DOUBLE AS threshold_value,
                ROUND(avg_transit_days - baseline_transit_mean, 2)::DOUBLE AS delta_value,
                {owner_carrier}::VARCHAR AS owner_category,
                (
                    'Escalate transit spike to ' || carrier_code || ' on ' || lane
                    || ' (' || direction || '): avg transit rose to '
                    || printf('%.2fd', avg_transit_days)
                    || ' vs ' || printf('%.2fd', baseline_transit_mean)
                    || ' baseline (+' || printf('%.2fd', avg_transit_days - baseline_transit_mean)
                    || ').'
                )::VARCHAR AS recommended_action
            FROM joined
            WHERE avg_transit_days IS NOT NULL
              AND baseline_transit_weeks >= 2
              AND baseline_transit_std IS NOT NULL
              AND avg_transit_days > (
                  baseline_transit_mean
                  + {TRANSIT_ZSCORE_THRESHOLD} * GREATEST(baseline_transit_std, 0.01)
              )
              AND (avg_transit_days - baseline_transit_mean) >= {TRANSIT_MIN_DELTA_DAYS}
        ),
        lag_alerts AS (
            SELECT
                week_start,
                carrier_code,
                direction,
                lane,
                'Injection Lag'::VARCHAR AS alert_type,
                CASE
                    WHEN avg_injection_lag_hours > {INJECTION_LAG_CRITICAL_HOURS}
                        THEN 'CRITICAL'
                    ELSE 'WARNING'
                END::VARCHAR AS severity,
                'avg_injection_lag_hours'::VARCHAR AS metric_name,
                ROUND(avg_injection_lag_hours, 2)::DOUBLE AS current_value,
                ROUND(baseline_lag_mean, 2)::DOUBLE AS baseline_mean,
                ROUND(baseline_lag_std, 2)::DOUBLE AS baseline_std,
                CASE
                    WHEN avg_injection_lag_hours > {INJECTION_LAG_CRITICAL_HOURS}
                        THEN {INJECTION_LAG_CRITICAL_HOURS}
                    ELSE {INJECTION_LAG_THRESHOLD_HOURS}
                END::DOUBLE AS threshold_value,
                ROUND(
                    avg_injection_lag_hours - COALESCE(
                        baseline_lag_mean,
                        CASE
                            WHEN avg_injection_lag_hours > {INJECTION_LAG_CRITICAL_HOURS}
                                THEN {INJECTION_LAG_CRITICAL_HOURS}
                            ELSE {INJECTION_LAG_THRESHOLD_HOURS}
                        END
                    ),
                    2
                )::DOUBLE AS delta_value,
                CASE
                    WHEN direction = 'inbound_return' THEN {owner_integration}
                    ELSE {owner_hub}
                END::VARCHAR AS owner_category,
                (
                    CASE
                        WHEN direction = 'inbound_return'
                            THEN 'Check inbound return scan feed for '
                        ELSE 'Audit hub handover backlog for '
                    END
                    || carrier_code || ' on ' || lane || ' (' || direction
                    || '): avg lag is ' || printf('%.2fh', avg_injection_lag_hours)
                    || ' (threshold '
                    || printf('%.1fh',
                        CASE
                            WHEN avg_injection_lag_hours > {INJECTION_LAG_CRITICAL_HOURS}
                                THEN {INJECTION_LAG_CRITICAL_HOURS}
                            ELSE {INJECTION_LAG_THRESHOLD_HOURS}
                        END
                    )
                    || ').'
                )::VARCHAR AS recommended_action
            FROM joined
            WHERE avg_injection_lag_hours IS NOT NULL
              AND avg_injection_lag_hours > {INJECTION_LAG_THRESHOLD_HOURS}
        ),
        all_alerts AS (
            SELECT * FROM sla_alerts
            UNION ALL
            SELECT * FROM transit_alerts
            UNION ALL
            SELECT * FROM lag_alerts
        )
        SELECT *
        FROM all_alerts
        ORDER BY
            CASE severity WHEN 'CRITICAL' THEN 1 ELSE 2 END,
            alert_type,
            carrier_code,
            direction,
            lane
    """
    conn.execute(query)
    return conn.execute(
        f"""
        SELECT *
        FROM {TABLE_DEVIATION_ALERTS}
        ORDER BY
            CASE severity WHEN 'CRITICAL' THEN 1 ELSE 2 END,
            alert_type,
            carrier_code,
            direction,
            lane
        """
    ).fetchdf()


def compute_overall_summary(conn: duckdb.DuckDBPyConnection) -> dict[str, Any]:
    """Compute overall latest-week KPIs and week-over-week deltas."""
    week_rows = conn.execute(
        f"""
        SELECT DISTINCT CAST(week_start AS DATE) AS week_start
        FROM {TABLE_CLEAN_SHIPMENTS}
        WHERE week_start IS NOT NULL
        ORDER BY week_start DESC
        LIMIT 2
        """
    ).fetchall()

    total_all_weeks_row = conn.execute(
        f"SELECT COUNT(*)::BIGINT FROM {TABLE_CLEAN_SHIPMENTS}"
    ).fetchone()
    total_shipments_all_weeks = int(total_all_weeks_row[0]) if total_all_weeks_row else 0

    active_alert_count = 0
    critical_alert_count = 0
    if _table_exists(conn, TABLE_DEVIATION_ALERTS):
        alert_row = conn.execute(
            f"""
            SELECT
                COUNT(*)::BIGINT,
                COUNT(*) FILTER (WHERE severity = 'CRITICAL')::BIGINT
            FROM {TABLE_DEVIATION_ALERTS}
            """
        ).fetchone()
        if alert_row:
            active_alert_count = int(alert_row[0])
            critical_alert_count = int(alert_row[1])

    if not week_rows:
        return {
            "latest_week": None,
            "previous_week": None,
            "total_shipments": 0,
            "delivered_count": 0,
            "lost_claim_count": 0,
            "delayed_count": 0,
            "in_transit_count": 0,
            "otd_rate_pct": 0.0,
            "otd_delta_pp": None,
            "first_attempt_success_pct": 0.0,
            "avg_transit_days": 0.0,
            "transit_delta_days": None,
            "p95_transit_days": 0.0,
            "avg_injection_lag_hours": 0.0,
            "lag_delta_hours": None,
            "active_alert_count": active_alert_count,
            "critical_alert_count": critical_alert_count,
            "total_shipments_all_weeks": total_shipments_all_weeks,
        }

    latest_week = week_rows[0][0]
    previous_week = week_rows[1][0] if len(week_rows) > 1 else None

    agg_sql = f"""
        SELECT
            COUNT(*)::BIGINT AS total_shipments,
            COUNT(*) FILTER (
                WHERE parcel_status IN ('delivered', 'delayed') AND delivered_at IS NOT NULL
            )::BIGINT AS delivered_count,
            COUNT(*) FILTER (WHERE parcel_status = 'lost_claim')::BIGINT AS lost_claim_count,
            COUNT(*) FILTER (WHERE parcel_status = 'delayed')::BIGINT AS delayed_count,
            COUNT(*) FILTER (WHERE parcel_status = 'in_transit')::BIGINT AS in_transit_count,
            (
                100.0 * COUNT(*) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                      AND (
                          epoch(CAST(delivered_at AS TIMESTAMP))
                          - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                      ) / 86400.0 <= promised_sla_days
                ) / NULLIF(
                    COUNT(*) FILTER (
                        WHERE parcel_status IN ('delivered', 'delayed')
                          AND delivered_at IS NOT NULL
                    ),
                    0
                )
            )::DOUBLE AS otd_rate_pct,
            (
                100.0 * COUNT(*) FILTER (
                    WHERE parcel_status IN ('delivered', 'delayed')
                      AND delivered_at IS NOT NULL
                      AND first_attempt_at IS NOT NULL
                      AND CAST(first_attempt_at AS DATE) = CAST(delivered_at AS DATE)
                ) / NULLIF(
                    COUNT(*) FILTER (
                        WHERE parcel_status IN ('delivered', 'delayed')
                          AND delivered_at IS NOT NULL
                    ),
                    0
                )
            )::DOUBLE AS first_attempt_success_pct,
            AVG(
                (
                    epoch(CAST(delivered_at AS TIMESTAMP))
                    - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                ) / 86400.0
            ) FILTER (
                WHERE parcel_status IN ('delivered', 'delayed')
                  AND delivered_at IS NOT NULL
            )::DOUBLE AS avg_transit_days,
            QUANTILE_CONT(
                (
                    epoch(CAST(delivered_at AS TIMESTAMP))
                    - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                ) / 86400.0,
                0.95
            ) FILTER (
                WHERE parcel_status IN ('delivered', 'delayed')
                  AND delivered_at IS NOT NULL
            )::DOUBLE AS p95_transit_days,
            AVG(
                (
                    epoch(CAST(carrier_handed_over_at AS TIMESTAMP))
                    - epoch(CAST(pallet_injected_at AS TIMESTAMP))
                ) / 3600.0
            ) FILTER (
                WHERE carrier_handed_over_at IS NOT NULL
                  AND pallet_injected_at IS NOT NULL
            )::DOUBLE AS avg_injection_lag_hours
        FROM {TABLE_CLEAN_SHIPMENTS}
        WHERE CAST(week_start AS DATE) = ?
    """

    cur = conn.execute(agg_sql, [latest_week]).fetchone()
    prev = conn.execute(agg_sql, [previous_week]).fetchone() if previous_week is not None else None

    def _round2(val: float | None) -> float:
        return round(float(val), 2) if val is not None else 0.0

    def _delta(cur_val: float | None, prev_val: float | None) -> float | None:
        if cur_val is None or prev_val is None:
            return None
        return round(float(cur_val) - float(prev_val), 2)

    cur_otd = cur[5] if cur else None
    cur_first_attempt = cur[6] if cur else None
    cur_transit = cur[7] if cur else None
    cur_p95 = cur[8] if cur else None
    cur_lag = cur[9] if cur else None

    return {
        "latest_week": latest_week.isoformat() if hasattr(latest_week, "isoformat") else str(latest_week),
        "previous_week": (
            previous_week.isoformat()
            if previous_week is not None and hasattr(previous_week, "isoformat")
            else (str(previous_week) if previous_week is not None else None)
        ),
        "total_shipments": int(cur[0]) if cur else 0,
        "delivered_count": int(cur[1]) if cur else 0,
        "lost_claim_count": int(cur[2]) if cur else 0,
        "delayed_count": int(cur[3]) if cur else 0,
        "in_transit_count": int(cur[4]) if cur else 0,
        "otd_rate_pct": _round2(cur_otd),
        "otd_delta_pp": _delta(cur_otd, prev[5] if prev else None),
        "first_attempt_success_pct": _round2(cur_first_attempt),
        "avg_transit_days": _round2(cur_transit),
        "transit_delta_days": _delta(cur_transit, prev[7] if prev else None),
        "p95_transit_days": _round2(cur_p95),
        "avg_injection_lag_hours": _round2(cur_lag),
        "lag_delta_hours": _delta(cur_lag, prev[9] if prev else None),
        "active_alert_count": active_alert_count,
        "critical_alert_count": critical_alert_count,
        "total_shipments_all_weeks": total_shipments_all_weeks,
    }


def get_claims_log(conn: duckdb.DuckDBPyConnection) -> pd.DataFrame:
    """Return all clean shipments marked as lost_claim, newest first."""
    return conn.execute(
        f"""
        SELECT *
        FROM {TABLE_CLEAN_SHIPMENTS}
        WHERE parcel_status = 'lost_claim'
        ORDER BY pallet_injected_at DESC
        """
    ).fetchdf()


def get_hub_injection_summary(conn: duckdb.DuckDBPyConnection) -> pd.DataFrame:
    """Aggregate latest-week vs baseline injection lag by hub and weekend indicator."""
    baseline_days = BASELINE_ROLLING_WEEKS * 7
    return conn.execute(
        f"""
        WITH latest_week AS (
            SELECT MAX(CAST(week_start AS DATE)) AS max_week
            FROM {TABLE_CLEAN_SHIPMENTS}
        ),
        tagged AS (
            SELECT
                s.hub_code,
                (dayofweek(CAST(s.pallet_injected_at AS TIMESTAMP)) IN (0, 6)) AS is_weekend,
                CAST(s.week_start AS DATE) AS week_start,
                (
                    epoch(CAST(s.carrier_handed_over_at AS TIMESTAMP))
                    - epoch(CAST(s.pallet_injected_at AS TIMESTAMP))
                ) / 3600.0 AS injection_lag_hours,
                lw.max_week
            FROM {TABLE_CLEAN_SHIPMENTS} s
            CROSS JOIN latest_week lw
            WHERE lw.max_week IS NOT NULL
              AND s.pallet_injected_at IS NOT NULL
        ),
        latest_agg AS (
            SELECT
                hub_code,
                is_weekend,
                COUNT(*)::BIGINT AS shipment_count,
                AVG(injection_lag_hours) FILTER (WHERE injection_lag_hours IS NOT NULL)::DOUBLE
                    AS latest_avg_lag_hours
            FROM tagged
            WHERE week_start = max_week
            GROUP BY hub_code, is_weekend
        ),
        baseline_agg AS (
            SELECT
                hub_code,
                is_weekend,
                COUNT(*)::BIGINT AS baseline_shipment_count,
                AVG(injection_lag_hours) FILTER (WHERE injection_lag_hours IS NOT NULL)::DOUBLE
                    AS baseline_avg_lag_hours
            FROM tagged
            WHERE week_start < max_week
              AND week_start >= max_week - CAST({baseline_days} AS INTEGER)
            GROUP BY hub_code, is_weekend
        )
        SELECT
            COALESCE(l.hub_code, b.hub_code) AS hub_code,
            COALESCE(l.is_weekend, b.is_weekend) AS is_weekend,
            COALESCE(l.shipment_count, 0)::BIGINT AS shipment_count,
            COALESCE(b.baseline_shipment_count, 0)::BIGINT AS baseline_shipment_count,
            ROUND(l.latest_avg_lag_hours, 2)::DOUBLE AS latest_avg_lag_hours,
            ROUND(b.baseline_avg_lag_hours, 2)::DOUBLE AS baseline_avg_lag_hours,
            ROUND(
                l.latest_avg_lag_hours - b.baseline_avg_lag_hours,
                2
            )::DOUBLE AS lag_delta_hours
        FROM latest_agg l
        FULL OUTER JOIN baseline_agg b
            ON l.hub_code = b.hub_code
           AND l.is_weekend = b.is_weekend
        ORDER BY hub_code, is_weekend
        """
    ).fetchdf()


def run_kpi_engine(csv_path: Path | str, db_path: Path | str = DEFAULT_DB_PATH) -> dict[str, Any]:
    """Run full ingestion -> quality gate -> KPI -> deviation pipeline for a shipment CSV."""
    from src.quality_checks import persist_quality_results, validate_shipments

    raw_df = pd.read_csv(csv_path)
    clean_df, quarantine_df, scorecard = validate_shipments(raw_df)

    db_target = str(db_path)
    if db_target != ":memory:":
        Path(db_target).parent.mkdir(parents=True, exist_ok=True)

    conn = duckdb.connect(db_target)
    try:
        persist_quality_results(conn, clean_df, quarantine_df, scorecard)
        kpi_df = compute_kpis(conn)
        alerts_df = detect_deviations(conn)
        summary = compute_overall_summary(conn)
        claims_df = get_claims_log(conn)
        hub_lag_df = get_hub_injection_summary(conn)
    finally:
        conn.close()

    return {
        "scorecard": scorecard,
        "summary": summary,
        "kpi_df": kpi_df,
        "alerts_df": alerts_df,
        "claims_df": claims_df,
        "quarantine_df": quarantine_df,
        "hub_lag_df": hub_lag_df,
    }
