#!/usr/bin/env python3
"""Deterministic synthetic multi-carrier European parcel shipment generator.

Generates realistic shipment lifecycle logs across 6 carriers, 8 lanes,
2 directions (outbound / inbound_return), and 4 hubs, with:
- Stable, healthy SLA baselines in Weeks 1-9
- Operational deviations in Weeks 10-12:
  1. DE->IT / GLS_EURO (outbound) hub bottleneck (transit ~2.4 -> ~4.6d, OTD < 80%)
  2. DE->CH (inbound_return) scan/handover & return lag (SWISS_POST / DHL_EU)
  3. Weekend pallet-injection backlog at HUB_BER_02 (lag 24-36h on Sat/Sun)
- ~2.5% injected data quality defects across 5 mutually exclusive categories:
  duplicate_tracking, missing_carrier, timestamp_inversion, negative_weight, unknown_country
"""

from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

import numpy as np
import pandas as pd

# Allow running directly as `python scripts/generate_shipments.py` from repo root.
PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import (  # noqa: E402
    CARRIERS,
    DEFAULT_NUM_SHIPMENTS,
    DEFAULT_NUM_WEEKS,
    DEFAULT_RAW_CSV,
    DEFAULT_SEED,
    DEFAULT_START_DATE,
    DIRECTIONS,
    HUB_CODES,
    LANE_BASE_SLA_DAYS,
    LANES,
    REQUIRED_COLUMNS,
)

TIMESTAMP_FMT = "%Y-%m-%d %H:%M:%S"

# Baseline mean transit days (carrier_handed_over_at -> delivered_at) per destination.
# Tuned so total time from pallet injection comfortably fits within LANE_BASE_SLA_DAYS
# and baseline OTD stays around 93-97%.
LANE_BASELINE_TRANSIT_DAYS: dict[str, float] = {
    "NL": 1.15,
    "PL": 1.80,
    "FR": 1.85,
    "CH": 1.90,
    "IT": 2.40,
    "SE": 2.55,
    "ES": 3.25,
    "GB": 3.35,
}

LANE_BASELINE_TRANSIT_STD: dict[str, float] = {
    "NL": 0.34,
    "PL": 0.44,
    "FR": 0.45,
    "CH": 0.45,
    "IT": 0.52,
    "SE": 0.52,
    "ES": 0.62,
    "GB": 0.62,
}

CARRIER_PREFIXES: dict[str, str] = {
    "DHL_EU": "DHL",
    "DPD_INT": "DPD",
    "GLS_EURO": "GLS",
    "POSTNORD": "PND",
    "CORREOS_EXP": "COR",
    "SWISS_POST": "SWP",
}

CARRIER_TRANSIT_OFFSET_DAYS: dict[str, float] = {
    "DHL_EU": -0.04,
    "DPD_INT": 0.02,
    "GLS_EURO": 0.00,
    "POSTNORD": 0.05,
    "CORREOS_EXP": 0.06,
    "SWISS_POST": -0.05,
}

HUB_BASE_LAG_HOURS: dict[str, float] = {
    "HUB_BER_01": 6.0,
    "HUB_BER_02": 6.8,
    "HUB_FRA_01": 6.2,
    "HUB_MUC_01": 6.4,
}

# Day-of-week weights (Mon..Sun): realistic weekday bias with substantial weekend volume.
DOW_PROBS = np.array([0.16, 0.16, 0.15, 0.15, 0.14, 0.12, 0.12], dtype=float)
HUB_PROBS = np.array([0.25, 0.27, 0.24, 0.24], dtype=float)

DEFECT_TYPES: tuple[str, ...] = (
    "duplicate_tracking",
    "missing_carrier",
    "timestamp_inversion",
    "negative_weight",
    "unknown_country",
)


def _allocate_cell_counts(
    rng: np.random.Generator,
    num_shipments: int,
    num_weeks: int,
) -> dict[tuple[int, str, str, tuple[str, str]], int]:
    """Allocate shipment counts across every (week, carrier, direction, lane) cell.

    Guarantees a baseline floor per cell so rolling baselines stay stable while
    keeping outbound dominant (~73-75%) and inbound_return well populated (~25-27%).
    """
    combos = [
        (week_idx, carrier, direction, lane)
        for week_idx in range(num_weeks)
        for carrier in CARRIERS
        for direction in DIRECTIONS
        for lane in LANES
    ]
    n_cells = len(combos)
    if num_shipments < n_cells:
        raise ValueError(
            f"num_shipments ({num_shipments}) must be >= total (week, carrier, direction, lane) "
            f"cells ({n_cells})."
        )

    outbound_cells = [c for c in combos if c[2] == "outbound"]
    inbound_cells = [c for c in combos if c[2] == "inbound_return"]

    # Guarantee strong per-cell floors when dataset is large enough while preserving
    # a realistic outbound-dominant split (~73% outbound / ~27% inbound) at all sizes.
    if num_shipments >= 20_000:
        out_floor, in_floor = 10, 9
    elif num_shipments >= n_cells * 2:
        out_floor, in_floor = 1, 1
    else:
        out_floor, in_floor = 1, 1

    counts: dict[tuple[int, str, str, tuple[str, str]], int] = {}
    for c in outbound_cells:
        counts[c] = out_floor
    for c in inbound_cells:
        counts[c] = in_floor

    assigned = out_floor * len(outbound_cells) + in_floor * len(inbound_cells)
    remaining = num_shipments - assigned

    if remaining > 0:
        weights = np.array(
            [0.86 if c[2] == "outbound" else 0.14 for c in combos],
            dtype=float,
        )
        # Small boost on key lanes/carriers for realistic distribution.
        for idx, (_, carrier, direction, lane) in enumerate(combos):
            dest = lane[1]
            if dest in ("IT", "CH", "FR"):
                weights[idx] *= 1.10
            if direction == "inbound_return" and dest == "CH" and carrier in ("SWISS_POST", "DHL_EU"):
                weights[idx] *= 1.35
            if direction == "outbound" and dest == "IT" and carrier == "GLS_EURO":
                weights[idx] *= 1.30

        probs = weights / weights.sum()
        extras = rng.multinomial(remaining, probs)
        for combo, extra in zip(combos, extras, strict=True):
            counts[combo] += int(extra)

    return counts


def _format_ts(ts: pd.Timestamp | None) -> str:
    if ts is None or pd.isna(ts):
        return ""
    return ts.strftime(TIMESTAMP_FMT)


def generate_shipments(
    num_shipments: int = DEFAULT_NUM_SHIPMENTS,
    num_weeks: int = DEFAULT_NUM_WEEKS,
    seed: int = DEFAULT_SEED,
    start_date: str = DEFAULT_START_DATE,
    defect_rate: float = 0.025,
) -> tuple[pd.DataFrame, dict[str, int]]:
    """Generate a deterministic shipment DataFrame and defect count summary."""
    if num_weeks < 1:
        raise ValueError(f"num_weeks ({num_weeks}) must be >= 1.")
    try:
        parsed_start = dt.date.fromisoformat(start_date)
    except ValueError as exc:
        raise ValueError(
            f"start_date '{start_date}' must be a valid ISO date (YYYY-MM-DD)."
        ) from exc
    if parsed_start.weekday() != 0:
        raise ValueError(
            f"start_date '{start_date}' must be a Monday (got weekday={parsed_start.weekday()})."
        )

    rng = np.random.default_rng(seed)
    start_ts = pd.Timestamp(parsed_start)

    # Weeks 10-12 (0-based indices 9..11), or last 3 weeks if num_weeks < 12.
    anomaly_start_week = max(0, num_weeks - 3) if num_weeks < 12 else 9
    anomaly_span = max(1, num_weeks - anomaly_start_week)

    cell_counts = _allocate_cell_counts(rng, num_shipments=num_shipments, num_weeks=num_weeks)

    rows: list[dict[str, object]] = []
    for (week_idx, carrier, direction, (origin, dest)), count in cell_counts.items():
        week_start = start_ts + pd.Timedelta(days=week_idx * 7)
        sla_days = LANE_BASE_SLA_DAYS[dest]
        is_anomaly_week = week_idx >= anomaly_start_week

        base_transit = (
            LANE_BASELINE_TRANSIT_DAYS[dest]
            + CARRIER_TRANSIT_OFFSET_DAYS[carrier]
            + (0.10 if direction == "inbound_return" else 0.0)
        )
        base_transit_std = LANE_BASELINE_TRANSIT_STD[dest]

        dow_offsets = rng.choice(7, size=count, p=DOW_PROBS)
        inj_hours = rng.integers(6, 23, size=count)
        inj_mins = rng.integers(0, 60, size=count)
        inj_secs = rng.integers(0, 60, size=count)
        hubs = rng.choice(HUB_CODES, size=count, p=HUB_PROBS)
        weights = np.clip(rng.lognormal(mean=1.15, sigma=0.72, size=count), 0.35, 29.5)
        status_draws = rng.random(size=count)
        attempt_draws = rng.random(size=count)

        # Ensure baseline healthy OTD (~94-96%) with small realistic late tail (~3%).
        late_draws = rng.random(size=count)

        for i in range(count):
            dow = int(dow_offsets[i])
            hub = str(hubs[i])
            is_weekend = dow >= 5
            pallet_injected_at = week_start + pd.Timedelta(
                days=dow,
                hours=int(inj_hours[i]),
                minutes=int(inj_mins[i]),
                seconds=int(inj_secs[i]),
            )

            # 1) Injection lag (pallet_injected_at -> carrier_handed_over_at)
            lag_hours = float(rng.normal(HUB_BASE_LAG_HOURS[hub], 1.6))
            lag_hours = float(np.clip(lag_hours, 1.2, 13.5))

            # Anomaly C: Weekend pallet-injection backlog at HUB_BER_02 in Weeks 10-12.
            if is_anomaly_week and hub == "HUB_BER_02" and is_weekend:
                lag_hours = float(np.clip(rng.normal(30.0, 2.8), 24.0, 36.0))

            # Anomaly B (scan/handover lag): DE->CH inbound_return in Weeks 10-12.
            anomaly_step = max(0, week_idx - anomaly_start_week)
            ramp_frac = anomaly_step / max(1, anomaly_span - 1) if anomaly_span > 1 else 1.0
            is_ch_return_anomaly = (
                is_anomaly_week and origin == "DE" and dest == "CH" and direction == "inbound_return"
            )
            if is_ch_return_anomaly:
                if carrier == "SWISS_POST":
                    mean_lag = 23.5 + 5.5 * ramp_frac  # W10: 23.5h, W11: 26.25h, W12: 29.0h
                    lag_hours = float(np.clip(rng.normal(mean_lag, 2.0), 20.0, 34.0))
                elif carrier == "DHL_EU":
                    mean_lag = 19.5 + 3.5 * ramp_frac  # W10: 19.5h, W11: 21.25h, W12: 23.0h
                    lag_hours = float(np.clip(rng.normal(mean_lag, 1.6), 17.5, 27.0))

            handed_over_at = pallet_injected_at + pd.Timedelta(hours=lag_hours)

            # 2) Transit duration (carrier_handed_over_at -> delivered_at)
            is_it_gls_anomaly = (
                is_anomaly_week
                and origin == "DE"
                and dest == "IT"
                and carrier == "GLS_EURO"
                and direction == "outbound"
            )
            if is_it_gls_anomaly:
                # Anomaly A: DE->IT / GLS_EURO hub bottleneck (ramps W10->W12, avg ~4.6d,
                # peak W12 ~5.1d so BOTH W1-9 and rolling W4-11 baselines trigger transit spike).
                mean_transit = 4.10 + 1.05 * ramp_frac  # W10: 4.10d, W11: 4.63d, W12: 5.15d
                transit_days = float(np.clip(rng.normal(mean_transit, 0.65), 2.8, 7.6))
            elif is_ch_return_anomaly and carrier == "SWISS_POST":
                mean_transit = 2.95 + 1.00 * ramp_frac  # W10: 2.95d, W11: 3.45d, W12: 3.95d
                transit_days = float(np.clip(rng.normal(mean_transit, 0.48), 2.0, 5.8))
            elif is_ch_return_anomaly and carrier == "DHL_EU":
                mean_transit = 2.50 + 0.55 * ramp_frac  # W10: 2.50d, W11: 2.78d, W12: 3.05d
                transit_days = float(np.clip(rng.normal(mean_transit, 0.45), 1.6, 4.6))
            else:
                transit_days = float(rng.normal(base_transit, base_transit_std))
                # Small realistic late-delivery tail (~2.4%) on healthy lanes (~96-98% OTD).
                if late_draws[i] < 0.024:
                    transit_days = float(sla_days + rng.uniform(0.15, 0.80))
                else:
                    # Keep non-tail baseline deliveries comfortably inside SLA.
                    max_on_time = max(0.6, sla_days - (lag_hours / 24.0) - 0.08)
                    transit_days = float(np.clip(transit_days, 0.45, max_on_time))

            # 3) Parcel lifecycle status & delivery timestamps
            # Lost claims: ~1.4%. In-transit: mostly latest week (~2.5%) and small fraction in week N-1.
            in_transit_prob = 0.025 if week_idx == num_weeks - 1 else (0.008 if week_idx == num_weeks - 2 else 0.0)
            draw = float(status_draws[i])

            if draw < 0.014:
                parcel_status = "lost_claim"
                delivered_at: pd.Timestamp | None = None
                if attempt_draws[i] < 0.45:
                    attempt_days = float(np.clip(transit_days * rng.uniform(0.6, 0.9), 0.35, 5.0))
                    first_attempt_at: pd.Timestamp | None = handed_over_at + pd.Timedelta(days=attempt_days)
                else:
                    first_attempt_at = None
            elif draw < 0.014 + in_transit_prob:
                parcel_status = "in_transit"
                first_attempt_at = None
                delivered_at = None
            else:
                delivered_at = handed_over_at + pd.Timedelta(days=transit_days)
                if attempt_draws[i] < 0.91:
                    first_attempt_at = delivered_at
                else:
                    reattempt_gap = pd.Timedelta(hours=float(rng.uniform(14.0, 30.0)))
                    candidate = delivered_at - reattempt_gap
                    min_attempt = handed_over_at + pd.Timedelta(hours=4.0)
                    first_attempt_at = candidate if candidate >= min_attempt else handed_over_at

                # Mark late deliveries (exceeding promised SLA from handover) as delayed
                # while keeping delivered_at populated for accurate OTD calculation.
                is_late = (delivered_at - handed_over_at).total_seconds() / 86400.0 > sla_days
                parcel_status = "delayed" if is_late else "delivered"

            rows.append(
                {
                    "shipment_id": "",
                    "tracking_number": "",
                    "carrier_code": carrier,
                    "direction": direction,
                    "origin_country": origin,
                    "destination_country": dest,
                    "hub_code": hub,
                    "pallet_injected_at": _format_ts(pallet_injected_at),
                    "carrier_handed_over_at": _format_ts(handed_over_at),
                    "first_attempt_at": _format_ts(first_attempt_at),
                    "delivered_at": _format_ts(delivered_at),
                    "promised_sla_days": int(sla_days),
                    "weight_kg": round(float(weights[i]), 2),
                    "parcel_status": parcel_status,
                }
            )

    df = pd.DataFrame(rows)
    df = df.sort_values(
        by=["pallet_injected_at", "carrier_code", "destination_country", "hub_code"],
        kind="mergesort",
    ).reset_index(drop=True)

    # Assign deterministic unique shipment IDs and carrier-prefixed tracking numbers.
    n = len(df)
    df["shipment_id"] = [f"SHP-{idx + 1:06d}" for idx in range(n)]
    tracking_numbers = []
    for idx, carrier in enumerate(df["carrier_code"].tolist()):
        prefix = CARRIER_PREFIXES[carrier]
        check = (idx * 7 + 3) % 10
        tracking_numbers.append(f"TRK-{prefix}-{idx + 1:07d}-{check}")
    df["tracking_number"] = tracking_numbers

    # Inject mutually exclusive data quality defects (~2.5% total, evenly split across 5 types).
    total_defects = max(len(DEFECT_TYPES), int(round(n * defect_rate)))
    per_type = total_defects // len(DEFECT_TYPES)
    remainder = total_defects % len(DEFECT_TYPES)
    target_counts = {
        defect: per_type + (1 if i < remainder else 0)
        for i, defect in enumerate(DEFECT_TYPES)
    }

    # Prefer rows that already have valid delivery timestamps for timestamp_inversion.
    has_delivered = df["delivered_at"] != ""
    delivered_indices = df.index[has_delivered].to_numpy()
    inversion_pool = delivered_indices[delivered_indices > 0]
    inv_n = min(target_counts["timestamp_inversion"], len(inversion_pool))
    inv_indices = rng.choice(inversion_pool, size=inv_n, replace=False)
    chosen_set = set(int(x) for x in inv_indices)

    remaining_pool = np.array([i for i in range(1, n) if i not in chosen_set], dtype=int)
    other_defects = [d for d in DEFECT_TYPES if d != "timestamp_inversion"]
    other_total = sum(target_counts[d] for d in other_defects)
    other_picked = rng.choice(remaining_pool, size=other_total, replace=False)

    defect_indices: dict[str, np.ndarray] = {"timestamp_inversion": inv_indices}
    cursor = 0
    for defect in other_defects:
        cnt = target_counts[defect]
        defect_indices[defect] = other_picked[cursor : cursor + cnt]
        cursor += cnt

    all_defect_idx = set().union(*(set(int(x) for x in arr) for arr in defect_indices.values()))
    clean_donor_pool = np.array([i for i in range(n) if i not in all_defect_idx], dtype=int)

    # 1) Duplicate tracking_number (distinct shipment_id, copied tracking_number from an earlier clean row)
    for idx in defect_indices["duplicate_tracking"]:
        earlier = clean_donor_pool[clean_donor_pool < idx]
        donor_idx = int(rng.choice(earlier)) if len(earlier) > 0 else int(clean_donor_pool[0])
        df.at[int(idx), "tracking_number"] = df.at[donor_idx, "tracking_number"]

    # 2) Missing carrier_code
    for idx in defect_indices["missing_carrier"]:
        df.at[int(idx), "carrier_code"] = ""

    # 3) Impossible timestamp (delivered_at < pallet_injected_at)
    for idx in defect_indices["timestamp_inversion"]:
        inj_ts = pd.Timestamp(df.at[int(idx), "pallet_injected_at"])
        bad_delivered = inj_ts - pd.Timedelta(hours=float(rng.uniform(4.0, 36.0)))
        df.at[int(idx), "delivered_at"] = bad_delivered.strftime(TIMESTAMP_FMT)
        df.at[int(idx), "parcel_status"] = "delivered"

    # 4) Negative weight_kg
    for idx in defect_indices["negative_weight"]:
        df.at[int(idx), "weight_kg"] = -round(float(rng.uniform(0.5, 8.5)), 2)

    # 5) Unknown country code
    bad_countries = ("XX", "ZZ")
    for k, idx in enumerate(defect_indices["unknown_country"]):
        df.at[int(idx), "destination_country"] = bad_countries[k % len(bad_countries)]

    defect_summary = {defect: int(len(defect_indices[defect])) for defect in DEFECT_TYPES}

    df = df.loc[:, list(REQUIRED_COLUMNS)]
    return df, defect_summary


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Generate deterministic synthetic multi-carrier parcel shipment logs."
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=DEFAULT_RAW_CSV,
        help=f"Output CSV path (default: {DEFAULT_RAW_CSV})",
    )
    parser.add_argument(
        "--num-shipments",
        type=int,
        default=DEFAULT_NUM_SHIPMENTS,
        help=f"Number of shipment rows to generate (default: {DEFAULT_NUM_SHIPMENTS})",
    )
    parser.add_argument(
        "--num-weeks",
        type=int,
        default=DEFAULT_NUM_WEEKS,
        help=f"Number of weeks to simulate (default: {DEFAULT_NUM_WEEKS})",
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=DEFAULT_SEED,
        help=f"Random seed for deterministic output (default: {DEFAULT_SEED})",
    )
    parser.add_argument(
        "--start-date",
        type=str,
        default=DEFAULT_START_DATE,
        help=f"Simulation start date (Monday, YYYY-MM-DD; default: {DEFAULT_START_DATE})",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    try:
        df, defect_summary = generate_shipments(
            num_shipments=args.num_shipments,
            num_weeks=args.num_weeks,
            seed=args.seed,
            start_date=args.start_date,
        )
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    output_path: Path = args.output
    output_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(output_path, index=False)

    total_defects = sum(defect_summary.values())
    size_kb = output_path.stat().st_size / 1024.0
    print(f"Generated {len(df):,} rows -> {output_path} ({size_kb:,.1f} KB)")
    print(
        f"Defects injected: {total_defects:,} ({total_defects / len(df) * 100:.2f}%) -> "
        + ", ".join(f"{k}={v}" for k, v in defect_summary.items())
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
