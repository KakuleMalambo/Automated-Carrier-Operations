"""Unit tests for the data quality gate and quarantine layer."""

from __future__ import annotations

import json
from datetime import date

import duckdb
import numpy as np
import pandas as pd
import pytest

from src.config import (
    REQUIRED_COLUMNS,
    TABLE_CLEAN_SHIPMENTS,
    TABLE_DQ_SCORECARD,
    TABLE_QUARANTINE_RECORDS,
)
from src.quality_checks import (
    QualityScorecard,
    SchemaError,
    persist_quality_results,
    validate_shipments,
)


def _make_row(**overrides: object) -> dict[str, object]:
    """Return a valid baseline shipment row with optional field overrides."""
    row: dict[str, object] = {
        "shipment_id": "SHP-0001",
        "tracking_number": "TRK-0001",
        "carrier_code": "DHL_EU",
        "direction": "outbound",
        "origin_country": "DE",
        "destination_country": "IT",
        "hub_code": "HUB_BER_01",
        "pallet_injected_at": "2026-10-07 08:30:00",  # Wednesday -> Monday 2026-10-05
        "carrier_handed_over_at": "2026-10-07 14:00:00",
        "first_attempt_at": "2026-10-10 10:00:00",
        "delivered_at": "2026-10-10 10:00:00",
        "promised_sla_days": 4,
        "weight_kg": 2.5,
        "parcel_status": "delivered",
    }
    row.update(overrides)
    return row


def _make_df(rows: list[dict[str, object]]) -> pd.DataFrame:
    return pd.DataFrame(rows)


def test_missing_required_columns_raises_schema_error() -> None:
    df = _make_df([_make_row()]).drop(columns=["tracking_number", "weight_kg"])
    with pytest.raises(SchemaError) as exc_info:
        validate_shipments(df)
    message = str(exc_info.value)
    assert "tracking_number" in message
    assert "weight_kg" in message


def test_clean_batch_produces_perfect_scorecard_and_derived_columns() -> None:
    df = _make_df(
        [
            _make_row(
                shipment_id="SHP-1",
                tracking_number="TRK-1",
                origin_country="de",
                destination_country=" it ",
                pallet_injected_at="2026-10-07 08:30:00",
            ),
            _make_row(
                shipment_id="SHP-2",
                tracking_number="TRK-2",
                origin_country="DE",
                destination_country="FR",
                pallet_injected_at="2026-10-12 00:00:00",  # Monday
                carrier_handed_over_at=None,
                first_attempt_at=None,
                delivered_at=None,
                promised_sla_days="3",
                weight_kg="1.75",
                parcel_status="in_transit",
            ),
        ]
    )
    original_snapshot = df.copy(deep=True)

    clean_df, quarantine_df, scorecard = validate_shipments(df)

    # Caller's DataFrame must not be mutated
    pd.testing.assert_frame_equal(df, original_snapshot)

    assert len(clean_df) == 2
    assert len(quarantine_df) == 0
    assert list(clean_df.columns) == [*REQUIRED_COLUMNS, "lane", "week_start"]
    assert clean_df["origin_country"].tolist() == ["DE", "DE"]
    assert clean_df["destination_country"].tolist() == ["IT", "FR"]
    assert clean_df["lane"].tolist() == ["DE->IT", "DE->FR"]
    assert clean_df["week_start"].tolist() == [date(2026, 10, 5), date(2026, 10, 12)]
    assert pd.api.types.is_datetime64_any_dtype(clean_df["pallet_injected_at"])
    assert pd.api.types.is_datetime64_any_dtype(clean_df["delivered_at"])
    assert pd.api.types.is_integer_dtype(clean_df["promised_sla_days"])
    assert pd.api.types.is_float_dtype(clean_df["weight_kg"])

    assert scorecard == QualityScorecard(
        total_rows=2,
        clean_row_count=2,
        quarantined_row_count=0,
        completeness_pct=100.0,
        validity_pct=100.0,
        uniqueness_pct=100.0,
        defect_breakdown={},
    )
    assert scorecard.to_dict()["defect_breakdown"] == {}


@pytest.mark.parametrize(
    ("overrides", "expected_reason"),
    [
        ({"shipment_id": None}, "missing_shipment_id"),
        ({"shipment_id": "   "}, "missing_shipment_id"),
        ({"tracking_number": ""}, "missing_tracking_number"),
        ({"tracking_number": np.nan}, "missing_tracking_number"),
        ({"carrier_code": " \t "}, "missing_carrier_code"),
        ({"pallet_injected_at": None}, "missing_pallet_injected_at"),
        ({"pallet_injected_at": ""}, "missing_pallet_injected_at"),
        ({"pallet_injected_at": "not-a-date"}, "timestamp_inversion"),
        ({"delivered_at": "invalid-ts"}, "timestamp_inversion"),
        (
            {
                "pallet_injected_at": "2026-10-07 15:00:00",
                "carrier_handed_over_at": "2026-10-07 14:00:00",
            },
            "timestamp_inversion",
        ),
        (
            {
                "pallet_injected_at": "2026-10-07 15:00:00",
                "carrier_handed_over_at": None,
                "first_attempt_at": None,
                "delivered_at": "2026-10-06 10:00:00",
            },
            "timestamp_inversion",
        ),
        ({"weight_kg": 0}, "invalid_weight"),
        ({"weight_kg": -1.2}, "invalid_weight"),
        ({"weight_kg": None}, "invalid_weight"),
        ({"weight_kg": "heavy"}, "invalid_weight"),
        ({"weight_kg": float("inf")}, "invalid_weight"),
        ({"promised_sla_days": 0}, "invalid_sla_days"),
        ({"promised_sla_days": -2}, "invalid_sla_days"),
        ({"promised_sla_days": 1.5}, "invalid_sla_days"),
        ({"promised_sla_days": 2.9}, "invalid_sla_days"),
        ({"promised_sla_days": "3.5"}, "invalid_sla_days"),
        ({"promised_sla_days": None}, "invalid_sla_days"),
        ({"promised_sla_days": "fast"}, "invalid_sla_days"),
        ({"hub_code": None}, "missing_hub_code"),
        ({"hub_code": "   "}, "missing_hub_code"),
        ({"origin_country": "XX"}, "unknown_country_code"),
        ({"destination_country": "zz"}, "unknown_country_code"),
        ({"destination_country": "   "}, "unknown_country_code"),
        ({"origin_country": None}, "unknown_country_code"),
    ],
)
def test_individual_validation_rules(overrides: dict[str, object], expected_reason: str) -> None:
    df = _make_df([_make_row(**overrides)])
    clean_df, quarantine_df, scorecard = validate_shipments(df)

    assert len(clean_df) == 0
    assert len(quarantine_df) == 1
    assert quarantine_df.loc[0, "failure_reason"] == expected_reason
    assert scorecard.quarantined_row_count == 1
    assert scorecard.defect_breakdown == {expected_reason: 1}


def test_duplicate_tracking_keeps_first_occurrence() -> None:
    df = _make_df(
        [
            _make_row(shipment_id="SHP-1", tracking_number="TRK-DUP"),
            _make_row(shipment_id="SHP-2", tracking_number="TRK-DUP"),
            _make_row(shipment_id="SHP-3", tracking_number=" TRK-DUP "),
            _make_row(shipment_id="SHP-4", tracking_number="TRK-UNIQ"),
        ]
    )
    clean_df, quarantine_df, scorecard = validate_shipments(df)

    assert clean_df["shipment_id"].tolist() == ["SHP-1", "SHP-4"]
    assert quarantine_df["shipment_id"].tolist() == ["SHP-2", "SHP-3"]
    assert quarantine_df["failure_reason"].tolist() == [
        "duplicate_tracking",
        "duplicate_tracking",
    ]
    assert scorecard.uniqueness_pct == 50.0
    assert scorecard.completeness_pct == 100.0
    assert scorecard.validity_pct == 100.0
    assert scorecard.defect_breakdown == {"duplicate_tracking": 2}


def test_multiple_failures_concatenate_with_semicolon() -> None:
    df = _make_df(
        [
            _make_row(
                shipment_id=" ",
                tracking_number="TRK-BAD",
                carrier_code=None,
                pallet_injected_at="2026-10-10 12:00:00",
                delivered_at="2026-10-09 12:00:00",
                weight_kg=-3.0,
                promised_sla_days=0,
                destination_country="US",
            )
        ]
    )
    clean_df, quarantine_df, scorecard = validate_shipments(df)

    assert len(clean_df) == 0
    assert len(quarantine_df) == 1
    reasons = quarantine_df.loc[0, "failure_reason"].split(";")
    assert reasons == [
        "missing_shipment_id",
        "missing_carrier_code",
        "timestamp_inversion",
        "invalid_weight",
        "invalid_sla_days",
        "unknown_country_code",
    ]
    assert scorecard.defect_breakdown == {r: 1 for r in reasons}


def test_scorecard_exact_math() -> None:
    # 6 rows:
    # 0: clean (TRK-1)
    # 1: clean (TRK-2)
    # 2: missing shipment_id (completeness fail only)
    # 3: duplicate TRK-1 (uniqueness fail only)
    # 4: invalid weight + unknown country (validity fail only, counted once for validity_pct)
    # 5: missing carrier_code + duplicate TRK-2 + negative sla (all 3 dimensions fail)
    df = _make_df(
        [
            _make_row(shipment_id="SHP-1", tracking_number="TRK-1"),
            _make_row(shipment_id="SHP-2", tracking_number="TRK-2"),
            _make_row(shipment_id=None, tracking_number="TRK-3"),
            _make_row(shipment_id="SHP-4", tracking_number="TRK-1"),
            _make_row(
                shipment_id="SHP-5",
                tracking_number="TRK-5",
                weight_kg=-1.0,
                destination_country="ZZ",
            ),
            _make_row(
                shipment_id="SHP-6",
                tracking_number="TRK-2",
                carrier_code="",
                promised_sla_days=0,
            ),
        ]
    )
    clean_df, quarantine_df, scorecard = validate_shipments(df)

    assert len(clean_df) == 2
    assert len(quarantine_df) == 4
    assert scorecard.total_rows == 6
    assert scorecard.clean_row_count == 2
    assert scorecard.quarantined_row_count == 4
    assert scorecard.completeness_pct == round(4 / 6 * 100, 2)  # 66.67
    assert scorecard.validity_pct == round(4 / 6 * 100, 2)  # 66.67
    assert scorecard.uniqueness_pct == round(4 / 6 * 100, 2)  # 66.67
    assert scorecard.defect_breakdown == {
        "missing_shipment_id": 1,
        "missing_carrier_code": 1,
        "duplicate_tracking": 2,
        "invalid_weight": 1,
        "invalid_sla_days": 1,
        "unknown_country_code": 1,
    }


def test_empty_dataframe_edge_case() -> None:
    empty_df = pd.DataFrame(columns=list(REQUIRED_COLUMNS))
    clean_df, quarantine_df, scorecard = validate_shipments(empty_df)

    assert clean_df.empty
    assert quarantine_df.empty
    assert list(clean_df.columns) == [*REQUIRED_COLUMNS, "lane", "week_start"]
    assert list(quarantine_df.columns) == [*REQUIRED_COLUMNS, "failure_reason"]
    assert scorecard == QualityScorecard(
        total_rows=0,
        clean_row_count=0,
        quarantined_row_count=0,
        completeness_pct=100.0,
        validity_pct=100.0,
        uniqueness_pct=100.0,
        defect_breakdown={},
    )


def test_persist_quality_results_mixed_and_empty_tables() -> None:
    conn = duckdb.connect(":memory:")
    try:
        # Case 1: mixed clean + quarantine
        mixed_df = _make_df(
            [
                _make_row(shipment_id="SHP-1", tracking_number="TRK-1"),
                _make_row(
                    shipment_id="SHP-2",
                    tracking_number="TRK-2",
                    weight_kg=-5.0,
                    delivered_at="not-a-date",
                ),
            ]
        )
        clean_df, quarantine_df, scorecard = validate_shipments(mixed_df)
        persist_quality_results(conn, clean_df, quarantine_df, scorecard)

        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_CLEAN_SHIPMENTS}").fetchall() == [(1,)]
        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_QUARANTINE_RECORDS}").fetchall() == [(1,)]
        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_DQ_SCORECARD}").fetchall() == [(1,)]

        clean_types = dict(
            conn.execute(
                f"SELECT column_name, data_type FROM information_schema.columns "
                f"WHERE table_name = '{TABLE_CLEAN_SHIPMENTS}'"
            ).fetchall()
        )
        assert clean_types["week_start"] == "DATE"
        assert clean_types["pallet_injected_at"] == "TIMESTAMP"
        assert clean_types["carrier_handed_over_at"] == "TIMESTAMP"
        assert clean_types["first_attempt_at"] == "TIMESTAMP"
        assert clean_types["delivered_at"] == "TIMESTAMP"

        scorecard_rows = conn.execute(
            f"SELECT total_rows, clean_row_count, quarantined_row_count, "
            f"defect_breakdown_json FROM {TABLE_DQ_SCORECARD}"
        ).fetchall()
        assert len(scorecard_rows) == 1
        scorecard_row = scorecard_rows[0]
        assert scorecard_row[:3] == (2, 1, 1)
        assert json.loads(scorecard_row[3]) == {
            "invalid_weight": 1,
            "timestamp_inversion": 1,
        }

        # Case 2: clean only (empty quarantine)
        clean_only_df = _make_df(
            [
                _make_row(
                    shipment_id="SHP-3",
                    tracking_number="TRK-3",
                    carrier_handed_over_at=None,
                    first_attempt_at=None,
                    delivered_at=None,
                    parcel_status="in_transit",
                )
            ]
        )
        clean_df2, quarantine_df2, scorecard2 = validate_shipments(clean_only_df)
        persist_quality_results(conn, clean_df2, quarantine_df2, scorecard2)

        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_CLEAN_SHIPMENTS}").fetchall() == [(1,)]
        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_QUARANTINE_RECORDS}").fetchall() == [(0,)]
        clean_types2 = dict(
            conn.execute(
                f"SELECT column_name, data_type FROM information_schema.columns "
                f"WHERE table_name = '{TABLE_CLEAN_SHIPMENTS}'"
            ).fetchall()
        )
        assert clean_types2["delivered_at"] == "TIMESTAMP"
        assert clean_types2["week_start"] == "DATE"

        # Case 3: empty clean + empty quarantine
        empty_clean, empty_quarantine, empty_scorecard = validate_shipments(
            pd.DataFrame(columns=list(REQUIRED_COLUMNS))
        )
        persist_quality_results(conn, empty_clean, empty_quarantine, empty_scorecard)

        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_CLEAN_SHIPMENTS}").fetchall() == [(0,)]
        assert conn.execute(f"SELECT COUNT(*) FROM {TABLE_QUARANTINE_RECORDS}").fetchall() == [(0,)]
        empty_clean_types = dict(
            conn.execute(
                f"SELECT column_name, data_type FROM information_schema.columns "
                f"WHERE table_name = '{TABLE_CLEAN_SHIPMENTS}'"
            ).fetchall()
        )
        assert empty_clean_types["week_start"] == "DATE"
        assert empty_clean_types["pallet_injected_at"] == "TIMESTAMP"
    finally:
        conn.close()


def test_mixed_timezone_and_naive_timestamps_normalize_without_crash() -> None:
    df = _make_df(
        [
            _make_row(
                shipment_id="SHP-TZ-1",
                tracking_number="TRK-TZ-1",
                pallet_injected_at="2026-10-07 08:30:00+02:00",  # 06:30 UTC
                carrier_handed_over_at="2026-10-07 10:30:00+02:00",  # 08:30 UTC
                first_attempt_at="2026-10-09 09:00:00+00:00",
                delivered_at="2026-10-09 09:00:00+00:00",
            ),
            _make_row(
                shipment_id="SHP-TZ-2",
                tracking_number="TRK-TZ-2",
                pallet_injected_at="2026-10-07 08:30:00",  # naive treated as UTC
                carrier_handed_over_at="2026-10-07 12:30:00",
                first_attempt_at="2026-10-09 10:00:00-05:00",  # 15:00 UTC
                delivered_at="2026-10-09 15:00:00+00:00",
            ),
            _make_row(
                shipment_id="SHP-TZ-BAD",
                tracking_number="TRK-TZ-BAD",
                pallet_injected_at="2026-10-07 08:30:00+02:00",
                delivered_at="not-a-timestamp",
            ),
        ]
    )
    clean_df, quarantine_df, scorecard = validate_shipments(df)

    assert clean_df["shipment_id"].tolist() == ["SHP-TZ-1", "SHP-TZ-2"]
    assert clean_df["pallet_injected_at"].dt.tz is None
    assert clean_df.loc[0, "pallet_injected_at"] == pd.Timestamp("2026-10-07 06:30:00")
    assert clean_df.loc[1, "pallet_injected_at"] == pd.Timestamp("2026-10-07 08:30:00")
    assert clean_df.loc[1, "first_attempt_at"] == pd.Timestamp("2026-10-09 15:00:00")
    assert quarantine_df["shipment_id"].tolist() == ["SHP-TZ-BAD"]
    assert quarantine_df["failure_reason"].tolist() == ["timestamp_inversion"]
    assert scorecard.defect_breakdown == {"timestamp_inversion": 1}


def test_integer_float_sla_allowed_and_identifier_whitespace_trimmed() -> None:
    df = _make_df(
        [
            _make_row(
                shipment_id=" SHP-TRIM-1 ",
                tracking_number=" TRK-TRIM-1 ",
                carrier_code=" DHL_EU ",
                hub_code=" HUB_BER_01 ",
                direction=" outbound ",
                parcel_status=" delivered ",
                promised_sla_days=3.0,
            ),
            _make_row(
                shipment_id="SHP-TRIM-2",
                tracking_number="TRK-TRIM-2",
                promised_sla_days="4.0",
            ),
            _make_row(
                shipment_id="SHP-FRAC",
                tracking_number="TRK-FRAC",
                promised_sla_days=2.5,
            ),
        ]
    )
    clean_df, quarantine_df, _ = validate_shipments(df)

    assert clean_df["shipment_id"].tolist() == ["SHP-TRIM-1", "SHP-TRIM-2"]
    assert clean_df.loc[0, "tracking_number"] == "TRK-TRIM-1"
    assert clean_df.loc[0, "carrier_code"] == "DHL_EU"
    assert clean_df.loc[0, "hub_code"] == "HUB_BER_01"
    assert clean_df.loc[0, "direction"] == "outbound"
    assert clean_df.loc[0, "parcel_status"] == "delivered"
    assert clean_df["promised_sla_days"].tolist() == [3, 4]
    assert quarantine_df["shipment_id"].tolist() == ["SHP-FRAC"]
    assert quarantine_df["failure_reason"].tolist() == ["invalid_sla_days"]
