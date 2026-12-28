"""Data quality gate and quarantine layer for raw shipment datasets."""

from __future__ import annotations

import json
from dataclasses import dataclass

import duckdb
import numpy as np
import pandas as pd

from src.config import (
    NON_NULL_REQUIRED_FIELDS,
    REQUIRED_COLUMNS,
    TABLE_CLEAN_SHIPMENTS,
    TABLE_DQ_SCORECARD,
    TABLE_QUARANTINE_RECORDS,
    VALID_COUNTRIES,
)

TIMESTAMP_COLUMNS: tuple[str, ...] = (
    "pallet_injected_at",
    "carrier_handed_over_at",
    "first_attempt_at",
    "delivered_at",
)

CLEAN_DERIVED_COLUMNS: tuple[str, ...] = ("lane", "week_start")

_REQUIRED_COMPLETENESS_FIELDS: tuple[str, ...] = (
    *NON_NULL_REQUIRED_FIELDS,
    *(("hub_code",) if "hub_code" not in NON_NULL_REQUIRED_FIELDS else ()),
)

_TRIM_COLUMNS: tuple[str, ...] = (
    "shipment_id",
    "tracking_number",
    "carrier_code",
    "hub_code",
    "direction",
    "parcel_status",
)

_CLEAN_COLUMNS: tuple[str, ...] = (*REQUIRED_COLUMNS, *CLEAN_DERIVED_COLUMNS)
_QUARANTINE_COLUMNS: tuple[str, ...] = (*REQUIRED_COLUMNS, "failure_reason")

_CLEAN_SCHEMA_SQL: dict[str, str] = {
    "shipment_id": "VARCHAR",
    "tracking_number": "VARCHAR",
    "carrier_code": "VARCHAR",
    "direction": "VARCHAR",
    "origin_country": "VARCHAR",
    "destination_country": "VARCHAR",
    "hub_code": "VARCHAR",
    "pallet_injected_at": "TIMESTAMP",
    "carrier_handed_over_at": "TIMESTAMP",
    "first_attempt_at": "TIMESTAMP",
    "delivered_at": "TIMESTAMP",
    "promised_sla_days": "BIGINT",
    "weight_kg": "DOUBLE",
    "parcel_status": "VARCHAR",
    "lane": "VARCHAR",
    "week_start": "DATE",
}


class SchemaError(ValueError):
    """Raised when an input DataFrame is missing required schema columns."""


@dataclass(frozen=True)
class QualityScorecard:
    """Summary metrics produced by the shipment data quality gate."""

    total_rows: int
    clean_row_count: int
    quarantined_row_count: int
    completeness_pct: float
    validity_pct: float
    uniqueness_pct: float
    defect_breakdown: dict[str, int]

    def to_dict(self) -> dict[str, object]:
        """Serialize scorecard fields to a plain dictionary."""
        return {
            "total_rows": self.total_rows,
            "clean_row_count": self.clean_row_count,
            "quarantined_row_count": self.quarantined_row_count,
            "completeness_pct": self.completeness_pct,
            "validity_pct": self.validity_pct,
            "uniqueness_pct": self.uniqueness_pct,
            "defect_breakdown": dict(self.defect_breakdown),
        }


def _is_missing_series(series: pd.Series) -> pd.Series:
    """Return a boolean mask where values are null or empty/whitespace-only strings."""
    is_na = series.isna()
    if pd.api.types.is_string_dtype(series.dtype):
        is_blank = series.str.strip().eq("").fillna(False)
        return (is_na | is_blank).to_numpy(dtype=bool)
    if series.dtype == object:
        is_blank = series.map(
            lambda v: isinstance(v, str) and v.strip() == "",
            na_action="ignore",
        ).fillna(False)
        return (is_na | is_blank).to_numpy(dtype=bool)
    return is_na.to_numpy(dtype=bool)


def _normalize_optional_string(series: pd.Series) -> pd.Series:
    """Convert non-missing values to stripped strings and missing values to None."""
    missing = _is_missing_series(series)
    values = [
        None if is_miss else (val.strip() if isinstance(val, str) else str(val).strip())
        for val, is_miss in zip(series.tolist(), missing, strict=True)
    ]
    return pd.Series(values, index=series.index, dtype=object)


def _parse_timestamp_series(series: pd.Series) -> pd.Series:
    """Parse timestamps, normalizing timezone-aware or mixed-offset values to UTC-naive."""
    try:
        parsed = pd.to_datetime(series, errors="coerce", format="mixed")
    except ValueError:
        parsed = pd.to_datetime(series, errors="coerce", format="mixed", utc=True)
    if isinstance(parsed.dtype, pd.DatetimeTZDtype):
        parsed = parsed.dt.tz_convert("UTC").dt.tz_localize(None)
    return parsed


def _empty_clean_frame() -> pd.DataFrame:
    """Build an empty clean shipments DataFrame with canonical column types."""
    data: dict[str, pd.Series] = {}
    for col in _CLEAN_COLUMNS:
        if col in TIMESTAMP_COLUMNS:
            data[col] = pd.Series(dtype="datetime64[us]")
        elif col == "promised_sla_days":
            data[col] = pd.Series(dtype="int64")
        elif col == "weight_kg":
            data[col] = pd.Series(dtype="float64")
        else:
            data[col] = pd.Series(dtype="object")
    return pd.DataFrame(data)


def _empty_quarantine_frame() -> pd.DataFrame:
    """Build an empty quarantine DataFrame with canonical columns."""
    return pd.DataFrame({col: pd.Series(dtype="object") for col in _QUARANTINE_COLUMNS})


def validate_shipments(
    df: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, QualityScorecard]:
    """Validate raw shipment records, split clean vs quarantined rows, and compute scorecard.

    Args:
        df: Raw input DataFrame containing all ``REQUIRED_COLUMNS``.

    Returns:
        Tuple of ``(clean_df, quarantine_df, scorecard)``.

    Raises:
        SchemaError: If any column from ``REQUIRED_COLUMNS`` is missing.
    """
    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise SchemaError(
            f"Input DataFrame is missing required columns: {', '.join(missing_cols)}"
        )

    total_rows = len(df)
    if total_rows == 0:
        scorecard = QualityScorecard(
            total_rows=0,
            clean_row_count=0,
            quarantined_row_count=0,
            completeness_pct=100.0,
            validity_pct=100.0,
            uniqueness_pct=100.0,
            defect_breakdown={},
        )
        return _empty_clean_frame(), _empty_quarantine_frame(), scorecard

    # Work on a shallow copy containing only required columns so caller's df is never mutated.
    work = df.loc[:, list(REQUIRED_COLUMNS)].copy()

    # Track individual boolean failure masks aligned positionally to `work`.
    rule_masks: dict[str, np.ndarray] = {}

    # 1. Completeness checks (null or whitespace-only)
    completeness_failed = np.zeros(total_rows, dtype=bool)
    missing_by_field: dict[str, np.ndarray] = {}
    for field in _REQUIRED_COMPLETENESS_FIELDS:
        mask = _is_missing_series(work[field])
        missing_by_field[field] = mask
        rule_masks[f"missing_{field}"] = mask
        completeness_failed |= mask

    # 2. Uniqueness check on non-missing tracking_number (keep first occurrence)
    missing_tracking = missing_by_field["tracking_number"]
    norm_tracking = _normalize_optional_string(work["tracking_number"])
    dup_mask = (~missing_tracking) & norm_tracking.duplicated(keep="first").to_numpy(dtype=bool)
    rule_masks["duplicate_tracking"] = dup_mask

    # 3. Temporal consistency checks
    parsed_timestamps: dict[str, pd.Series] = {}
    timestamp_inversion = np.zeros(total_rows, dtype=bool)
    for col in TIMESTAMP_COLUMNS:
        raw_missing = _is_missing_series(work[col])
        parsed = _parse_timestamp_series(work[col])
        parsed_timestamps[col] = parsed
        unparseable = (~raw_missing) & parsed.isna().to_numpy(dtype=bool)
        timestamp_inversion |= unparseable

    for i, earlier_col in enumerate(TIMESTAMP_COLUMNS):
        earlier = parsed_timestamps[earlier_col]
        for later_col in TIMESTAMP_COLUMNS[i + 1 :]:
            later = parsed_timestamps[later_col]
            inverted = (
                earlier.notna().to_numpy(dtype=bool)
                & later.notna().to_numpy(dtype=bool)
                & (earlier > later).to_numpy(dtype=bool)
            )
            timestamp_inversion |= inverted
    rule_masks["timestamp_inversion"] = timestamp_inversion

    # 4. Domain bounds checks
    weight_num = pd.to_numeric(work["weight_kg"], errors="coerce")
    weight_arr = weight_num.to_numpy(dtype="float64", na_value=np.nan)
    invalid_weight = (~np.isfinite(weight_arr)) | (weight_arr <= 0)
    rule_masks["invalid_weight"] = invalid_weight

    sla_num = pd.to_numeric(work["promised_sla_days"], errors="coerce")
    sla_arr = sla_num.to_numpy(dtype="float64", na_value=np.nan)
    invalid_sla = (~np.isfinite(sla_arr)) | (sla_arr < 1) | (np.floor(sla_arr) != sla_arr)
    rule_masks["invalid_sla_days"] = invalid_sla

    origin_norm = _normalize_optional_string(work["origin_country"]).map(
        lambda v: v.upper() if v is not None else None
    )
    dest_norm = _normalize_optional_string(work["destination_country"]).map(
        lambda v: v.upper() if v is not None else None
    )
    origin_invalid = origin_norm.map(lambda v: v not in VALID_COUNTRIES).to_numpy(dtype=bool)
    dest_invalid = dest_norm.map(lambda v: v not in VALID_COUNTRIES).to_numpy(dtype=bool)
    unknown_country = origin_invalid | dest_invalid
    rule_masks["unknown_country_code"] = unknown_country

    validity_failed = timestamp_inversion | invalid_weight | invalid_sla | unknown_country

    # Combine reasons per row in deterministic order
    reason_order = tuple(rule_masks.keys())
    failure_reasons: list[str] = []
    is_quarantined = np.zeros(total_rows, dtype=bool)
    defect_breakdown: dict[str, int] = {}

    for reason in reason_order:
        count = int(rule_masks[reason].sum())
        if count > 0:
            defect_breakdown[reason] = count

    for idx in range(total_rows):
        row_reasons = [reason for reason in reason_order if rule_masks[reason][idx]]
        if row_reasons:
            is_quarantined[idx] = True
            failure_reasons.append(";".join(row_reasons))
        else:
            failure_reasons.append("")

    is_clean = ~is_quarantined

    # Build clean_df with typed columns and derived fields
    clean_df = work.loc[is_clean].copy().reset_index(drop=True)
    if len(clean_df) == 0:
        clean_df = _empty_clean_frame()
    else:
        for col in TIMESTAMP_COLUMNS:
            clean_df[col] = parsed_timestamps[col].loc[is_clean].reset_index(drop=True)
        clean_df["weight_kg"] = weight_num.loc[is_clean].astype("float64").reset_index(drop=True)
        clean_df["promised_sla_days"] = (
            sla_num.loc[is_clean].astype("int64").reset_index(drop=True)
        )
        for col in _TRIM_COLUMNS:
            clean_df[col] = _normalize_optional_string(clean_df[col])
        clean_df["origin_country"] = origin_norm.loc[is_clean].reset_index(drop=True)
        clean_df["destination_country"] = dest_norm.loc[is_clean].reset_index(drop=True)
        clean_df["lane"] = clean_df["origin_country"] + "->" + clean_df["destination_country"]
        injected = clean_df["pallet_injected_at"]
        clean_df["week_start"] = (
            injected.dt.normalize() - pd.to_timedelta(injected.dt.day_of_week, unit="D")
        ).dt.date
        clean_df = clean_df.loc[:, list(_CLEAN_COLUMNS)]

    # Build quarantine_df preserving original raw values plus failure_reason
    quarantine_df = work.loc[is_quarantined].copy().reset_index(drop=True)
    if len(quarantine_df) == 0:
        quarantine_df = _empty_quarantine_frame()
    else:
        quarantine_df["failure_reason"] = [
            reason for reason, flag in zip(failure_reasons, is_quarantined, strict=True) if flag
        ]
        quarantine_df = quarantine_df.loc[:, list(_QUARANTINE_COLUMNS)]

    completeness_pct = round(float((~completeness_failed).sum()) / total_rows * 100.0, 2)
    validity_pct = round(float((~validity_failed).sum()) / total_rows * 100.0, 2)
    uniqueness_pct = round(float((~dup_mask).sum()) / total_rows * 100.0, 2)

    scorecard = QualityScorecard(
        total_rows=total_rows,
        clean_row_count=int(len(clean_df)),
        quarantined_row_count=int(len(quarantine_df)),
        completeness_pct=completeness_pct,
        validity_pct=validity_pct,
        uniqueness_pct=uniqueness_pct,
        defect_breakdown=defect_breakdown,
    )
    return clean_df, quarantine_df, scorecard


def _quarantine_for_duckdb(quarantine_df: pd.DataFrame) -> pd.DataFrame:
    """Coerce quarantine columns to nullable strings for consistent DuckDB VARCHAR storage."""
    data: dict[str, list[str | None]] = {}
    for col in _QUARANTINE_COLUMNS:
        series = quarantine_df[col]
        is_na = series.isna().to_numpy(dtype=bool)
        data[col] = [
            None if missing else str(val)
            for val, missing in zip(series.tolist(), is_na, strict=True)
        ]
    return pd.DataFrame(data)


def persist_quality_results(
    conn: duckdb.DuckDBPyConnection,
    clean_df: pd.DataFrame,
    quarantine_df: pd.DataFrame,
    scorecard: QualityScorecard,
) -> None:
    """Persist clean shipments, quarantine records, and DQ scorecard tables in DuckDB.

    Uses ``CREATE OR REPLACE TABLE`` for idempotent reloads and preserves exact SQL
    column types even when ``clean_df`` or ``quarantine_df`` is empty.
    """
    # 1. clean_shipments
    if clean_df.empty:
        cols_ddl = ", ".join(f"{col} {dtype}" for col, dtype in _CLEAN_SCHEMA_SQL.items())
        conn.execute(f"CREATE OR REPLACE TABLE {TABLE_CLEAN_SHIPMENTS} ({cols_ddl})")
    else:
        select_exprs = ", ".join(
            f"CAST({col} AS {dtype}) AS {col}" for col, dtype in _CLEAN_SCHEMA_SQL.items()
        )
        conn.register("_tmp_clean_shipments", clean_df.loc[:, list(_CLEAN_COLUMNS)])
        try:
            conn.execute(
                f"CREATE OR REPLACE TABLE {TABLE_CLEAN_SHIPMENTS} AS "
                f"SELECT {select_exprs} FROM _tmp_clean_shipments"
            )
        finally:
            conn.unregister("_tmp_clean_shipments")

    # 2. quarantine_records
    if quarantine_df.empty:
        cols_ddl = ", ".join(f"{col} VARCHAR" for col in _QUARANTINE_COLUMNS)
        conn.execute(f"CREATE OR REPLACE TABLE {TABLE_QUARANTINE_RECORDS} ({cols_ddl})")
    else:
        quarantine_str_df = _quarantine_for_duckdb(quarantine_df)
        select_exprs = ", ".join(
            f"CAST({col} AS VARCHAR) AS {col}" for col in _QUARANTINE_COLUMNS
        )
        conn.register("_tmp_quarantine_records", quarantine_str_df)
        try:
            conn.execute(
                f"CREATE OR REPLACE TABLE {TABLE_QUARANTINE_RECORDS} AS "
                f"SELECT {select_exprs} FROM _tmp_quarantine_records"
            )
        finally:
            conn.unregister("_tmp_quarantine_records")

    # 3. dq_scorecard
    scorecard_df = pd.DataFrame(
        [
            {
                "total_rows": scorecard.total_rows,
                "clean_row_count": scorecard.clean_row_count,
                "quarantined_row_count": scorecard.quarantined_row_count,
                "completeness_pct": scorecard.completeness_pct,
                "validity_pct": scorecard.validity_pct,
                "uniqueness_pct": scorecard.uniqueness_pct,
                "defect_breakdown_json": json.dumps(scorecard.defect_breakdown, sort_keys=True),
            }
        ]
    )
    conn.register("_tmp_dq_scorecard", scorecard_df)
    try:
        conn.execute(
            f"CREATE OR REPLACE TABLE {TABLE_DQ_SCORECARD} AS "
            "SELECT "
            "CAST(total_rows AS BIGINT) AS total_rows, "
            "CAST(clean_row_count AS BIGINT) AS clean_row_count, "
            "CAST(quarantined_row_count AS BIGINT) AS quarantined_row_count, "
            "CAST(completeness_pct AS DOUBLE) AS completeness_pct, "
            "CAST(validity_pct AS DOUBLE) AS validity_pct, "
            "CAST(uniqueness_pct AS DOUBLE) AS uniqueness_pct, "
            "CAST(defect_breakdown_json AS VARCHAR) AS defect_breakdown_json "
            "FROM _tmp_dq_scorecard"
        )
    finally:
        conn.unregister("_tmp_dq_scorecard")
