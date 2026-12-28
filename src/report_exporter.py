"""Automated report exporter: Excel workbook, Markdown digest, and HTML email digest."""

from __future__ import annotations

import html
import json
import math
import textwrap
from dataclasses import asdict, is_dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from src.config import (
    INJECTION_LAG_CRITICAL_HOURS,
    INJECTION_LAG_THRESHOLD_HOURS,
    OTD_CRITICAL_THRESHOLD_PCT,
    OTD_WARNING_THRESHOLD_PCT,
)

# ---------------------------------------------------------------------------
# Color palette & reusable openpyxl styles
# ---------------------------------------------------------------------------
NAVY = "1B365D"
SLATE = "2C5282"
TEXT_DARK = "1E293B"
TEXT_MUTED = "475569"
BORDER_COLOR = "CBD5E1"
ZEBRA_BG = "F8FAFC"
CARD_BG = "EEF2F7"
WHITE = "FFFFFF"

GOOD_BG = "DCFCE7"
GOOD_FG = "166534"
WARN_BG = "FEF3C7"
WARN_FG = "92400E"
CRIT_BG = "FDE2E1"
CRIT_FG = "9B1C1C"
INFO_BG = "E0F2FE"
INFO_FG = "075985"

FONT_FAMILY = "Calibri"

_THIN_SIDE = Side(style="thin", color=BORDER_COLOR)
_HEADER_SIDE = Side(style="medium", color=NAVY)
_CELL_BORDER = Border(left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE)
_SECTION_BOTTOM_BORDER = Border(bottom=_HEADER_SIDE)

_FILL_NAVY = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
_FILL_SLATE = PatternFill(start_color=SLATE, end_color=SLATE, fill_type="solid")
_FILL_ZEBRA = PatternFill(start_color=ZEBRA_BG, end_color=ZEBRA_BG, fill_type="solid")
_FILL_CARD = PatternFill(start_color=CARD_BG, end_color=CARD_BG, fill_type="solid")
_FILL_WHITE = PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
_FILL_GOOD = PatternFill(start_color=GOOD_BG, end_color=GOOD_BG, fill_type="solid")
_FILL_WARN = PatternFill(start_color=WARN_BG, end_color=WARN_BG, fill_type="solid")
_FILL_CRIT = PatternFill(start_color=CRIT_BG, end_color=CRIT_BG, fill_type="solid")

_FONT_TITLE = Font(name=FONT_FAMILY, size=16, bold=True, color=WHITE)
_FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, italic=True, color="E2E8F0")
_FONT_SECTION = Font(name=FONT_FAMILY, size=11, bold=True, color=NAVY)
_FONT_TBL_HDR = Font(name=FONT_FAMILY, size=10, bold=True, color=WHITE)
_FONT_DATA = Font(name=FONT_FAMILY, size=10, color=TEXT_DARK)
_FONT_DATA_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color=TEXT_DARK)
_FONT_MUTED = Font(name=FONT_FAMILY, size=9, italic=True, color=TEXT_MUTED)
_FONT_GOOD = Font(name=FONT_FAMILY, size=10, bold=True, color=GOOD_FG)
_FONT_WARN = Font(name=FONT_FAMILY, size=10, bold=True, color=WARN_FG)
_FONT_CRIT = Font(name=FONT_FAMILY, size=10, bold=True, color=CRIT_FG)

_ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False)
_ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=False)
_ALIGN_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)

SHEET_EXEC_SUMMARY = "Executive Summary"
SHEET_ALERTS = "Deviation Alerts"
SHEET_BREAKDOWN = "Carrier × Lane Breakdown"
SHEET_LOGS = "Claims & Quarantine Log"

ALERT_COLUMNS: tuple[tuple[str, str], ...] = (
    ("week_start", "Week"),
    ("carrier_code", "Carrier"),
    ("direction", "Direction"),
    ("lane", "Lane"),
    ("alert_type", "Alert Type"),
    ("severity", "Severity"),
    ("metric_name", "Metric"),
    ("current_value", "Current"),
    ("baseline_mean", "Baseline Mean"),
    ("baseline_std", "Baseline Std"),
    ("threshold_value", "Threshold"),
    ("delta_value", "Delta"),
    ("owner_category", "Owner Category"),
    ("recommended_action", "Recommended Action"),
)

BREAKDOWN_COLUMNS: tuple[tuple[str, str], ...] = (
    ("week_start", "Week"),
    ("carrier_code", "Carrier"),
    ("direction", "Direction"),
    ("lane", "Lane"),
    ("total_shipments", "Total Shipments"),
    ("delivered_count", "Delivered"),
    ("in_transit_count", "In Transit"),
    ("delayed_count", "Delayed"),
    ("lost_claim_count", "Lost Claims"),
    ("otd_rate_pct", "OTD Rate %"),
    ("first_attempt_success_pct", "First-Attempt Success %"),
    ("avg_injection_lag_hours", "Avg Injection Lag (hrs)"),
    ("avg_transit_days", "Avg Transit Days"),
    ("p95_transit_days", "P95 Transit Days"),
)

CLAIMS_COLUMNS: tuple[tuple[str, str], ...] = (
    ("shipment_id", "Shipment ID"),
    ("tracking_number", "Tracking Number"),
    ("carrier_code", "Carrier"),
    ("direction", "Direction"),
    ("lane", "Lane"),
    ("hub_code", "Hub Code"),
    ("pallet_injected_at", "Pallet Injected At"),
    ("promised_sla_days", "Promised SLA (Days)"),
    ("weight_kg", "Weight (kg)"),
)

QUARANTINE_COLUMNS: tuple[tuple[str, str], ...] = (
    ("shipment_id", "Shipment ID"),
    ("tracking_number", "Tracking Number"),
    ("carrier_code", "Carrier"),
    ("direction", "Direction"),
    ("origin_country", "Origin Country"),
    ("destination_country", "Destination Country"),
    ("pallet_injected_at", "Pallet Injected At"),
    ("weight_kg", "Weight (kg)"),
    ("failure_reason", "Failure Reason"),
)

_SEVERITY_RANK = {"CRITICAL": 0, "WARNING": 1, "INFO": 2}

_FORMULA_PREFIXES = ("=", "+", "-", "@", "\t", "\r")  # Kept documented alongside _to_excel_value

_METRIC_LABELS: dict[str, tuple[str, str, str]] = {
    "otd_rate_pct": ("OTD Rate", "%", " pp"),
    "avg_injection_lag_hours": ("Avg Injection Lag", " h", " h"),
    "avg_transit_days": ("Avg Transit Days", " d", " d"),
    "p95_transit_days": ("P95 Transit Days", " d", " d"),
}

_DIRECTION_LABELS: dict[str, str] = {
    "outbound": "Outbound",
    "inbound_return": "Inbound Return",
}


def _humanize_metric(raw_metric: Any) -> tuple[str, str, str]:
    key = str(raw_metric).strip().lower()
    if key in _METRIC_LABELS:
        return _METRIC_LABELS[key]
    label = str(raw_metric).replace("_", " ").strip().title() or "N/A"
    return label, "", ""


def _humanize_direction(raw_dir: Any) -> str:
    key = str(raw_dir).strip().lower()
    if key in _DIRECTION_LABELS:
        return _DIRECTION_LABELS[key]
    return str(raw_dir).replace("_", " ").strip().title() or "N/A"


def _humanize_defect(raw_reason: str) -> str:
    cleaned = raw_reason.replace("_", " ").strip()
    if not cleaned:
        return "Unknown defect"
    return cleaned[:1].upper() + cleaned[1:]


def _fmt_metric_val(val: Any, unit: str) -> str:
    num = _safe_float(val)
    if num is None:
        return "N/A"
    return f"{num:,.2f}{unit}"


def _estimate_wrapped_lines(text: str, chars_per_line: int = 44) -> int:
    """Estimate wrapped line count accounting for explicit newlines and char wrap."""
    if not text:
        return 1
    total_lines = 0
    for paragraph in text.splitlines() or [""]:
        if not paragraph:
            total_lines += 1
        else:
            wrapped = textwrap.wrap(
                paragraph,
                width=chars_per_line,
                break_long_words=True,
                break_on_hyphens=False,
            )
            total_lines += max(1, len(wrapped))
    return max(1, total_lines)


# ---------------------------------------------------------------------------
# Internal normalization helpers
# ---------------------------------------------------------------------------
def _scorecard_to_dict(scorecard: Any) -> dict[str, Any]:
    """Normalize a QualityScorecard dataclass or plain dict into a standard dict."""
    if scorecard is None:
        raw: dict[str, Any] = {}
    elif is_dataclass(scorecard) and not isinstance(scorecard, type):
        raw = asdict(scorecard)
    elif isinstance(scorecard, dict):
        raw = dict(scorecard)
    else:
        raw = {
            "total_rows": getattr(scorecard, "total_rows", 0),
            "clean_row_count": getattr(scorecard, "clean_row_count", 0),
            "quarantined_row_count": getattr(scorecard, "quarantined_row_count", 0),
            "completeness_pct": getattr(scorecard, "completeness_pct", 0.0),
            "validity_pct": getattr(scorecard, "validity_pct", 0.0),
            "uniqueness_pct": getattr(scorecard, "uniqueness_pct", 0.0),
            "defect_breakdown": getattr(scorecard, "defect_breakdown", {}),
        }

    breakdown = raw.get("defect_breakdown")
    if isinstance(breakdown, str):
        try:
            parsed = json.loads(breakdown)
            breakdown = parsed if isinstance(parsed, dict) else {}
        except json.JSONDecodeError:
            breakdown = {}
    elif not isinstance(breakdown, dict):
        breakdown = {}

    return {
        "total_rows": int(_safe_float(raw.get("total_rows"), 0.0) or 0),
        "clean_row_count": int(_safe_float(raw.get("clean_row_count"), 0.0) or 0),
        "quarantined_row_count": int(_safe_float(raw.get("quarantined_row_count"), 0.0) or 0),
        "completeness_pct": float(_safe_float(raw.get("completeness_pct"), 0.0) or 0.0),
        "validity_pct": float(_safe_float(raw.get("validity_pct"), 0.0) or 0.0),
        "uniqueness_pct": float(_safe_float(raw.get("uniqueness_pct"), 0.0) or 0.0),
        "defect_breakdown": {
            str(k): int(_safe_float(v, 0.0) or 0) for k, v in breakdown.items()
        },
    }


def _safe_float(value: Any, default: float | None = None) -> float | None:
    """Convert value to float, returning default for None, NaN, or invalid strings."""
    if value is None:
        return default
    try:
        if isinstance(value, (bool, np.bool_)):
            return float(int(value))
        num = float(value)
        if math.isnan(num) or math.isinf(num):
            return default
        return num
    except (TypeError, ValueError):
        return default


def _safe_int(value: Any, default: int = 0) -> int:
    num = _safe_float(value)
    return int(round(num)) if num is not None else default


def _to_excel_value(value: Any) -> Any:
    """Convert pandas/numpy/date values to openpyxl-safe Python values."""
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(value, pd.Timestamp):
        if value.tzinfo is not None:
            return value.tz_localize(None).to_pydatetime()
        return value.to_pydatetime()
    if isinstance(value, datetime):
        return value.replace(tzinfo=None) if value.tzinfo is not None else value
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, np.integer):
        return int(value)
    if isinstance(value, np.floating):
        val = float(value)
        return None if (math.isnan(val) or math.isinf(val)) else val
    if isinstance(value, np.bool_):
        return bool(value)
    if isinstance(value, str) and value.startswith(_FORMULA_PREFIXES):
        return f"'{value}"
    return value


def _to_date_str(value: Any) -> str:
    """Format a week/date value cleanly as YYYY-MM-DD when possible."""
    if value is None:
        return "N/A"
    try:
        if pd.isna(value):
            return "N/A"
    except (TypeError, ValueError):
        pass
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%Y-%m-%d")
    text = str(value).strip()
    if len(text) >= 10 and text[4:5] == "-" and text[7:8] == "-":
        return text[:10]
    return text or "N/A"


def _fmt_num(value: Any, decimals: int = 2, suffix: str = "") -> str:
    num = _safe_float(value)
    if num is None:
        return "N/A"
    return f"{num:,.{decimals}f}{suffix}"


def _fmt_int(value: Any) -> str:
    return f"{_safe_int(value):,}"


def _fmt_delta(value: Any, decimals: int = 2, unit: str = "") -> str:
    num = _safe_float(value)
    if num is None:
        return "—"
    sign = "+" if num > 0 else ""
    return f"{sign}{num:.{decimals}f}{unit}"


def _sort_alerts(alerts_df: pd.DataFrame | None) -> pd.DataFrame:
    """Return alerts sorted by severity (CRITICAL first), then largest |delta|."""
    if alerts_df is None or alerts_df.empty:
        return pd.DataFrame()
    df = alerts_df.copy()
    if "severity" in df.columns:
        df["_sev_rank"] = (
            df["severity"]
            .astype(str)
            .str.upper()
            .map(_SEVERITY_RANK)
            .fillna(3)
            .astype(int)
        )
    else:
        df["_sev_rank"] = 3

    if "delta_value" in df.columns:
        df["_abs_delta"] = pd.to_numeric(df["delta_value"], errors="coerce").abs().fillna(0.0)
    else:
        df["_abs_delta"] = 0.0

    sort_cols = ["_sev_rank", "_abs_delta"]
    ascending = [True, False]
    if "week_start" in df.columns:
        sort_cols.append("week_start")
        ascending.append(False)
    for col in ("carrier_code", "direction", "lane"):
        if col in df.columns:
            sort_cols.append(col)
            ascending.append(True)

    df = df.sort_values(by=sort_cols, ascending=ascending, kind="mergesort")
    return df.drop(columns=["_sev_rank", "_abs_delta"]).reset_index(drop=True)


def _auto_fit_columns(
    ws: Worksheet,
    min_width: int = 10,
    max_width: int = 44,
    overrides: dict[int, float] | None = None,
) -> None:
    """Auto-fit worksheet column widths based on cell content lengths."""
    overrides = overrides or {}
    for col_idx in range(1, ws.max_column + 1):
        if col_idx in overrides:
            ws.column_dimensions[get_column_letter(col_idx)].width = overrides[col_idx]
            continue
        max_len = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
            cell_val = row[0]
            if cell_val is None:
                continue
            text = str(cell_val)
            # Ignore very long merged banner strings when sizing narrow columns
            for line in text.splitlines():
                if len(line) <= 80:
                    max_len = max(max_len, len(line))
        width = min(max(max_len + 3, min_width), max_width)
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def _configure_print(ws: Worksheet, landscape: bool = True) -> None:
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _write_section_title(ws: Worksheet, row: int, text: str, start_col: int, end_col: int) -> None:
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=end_col)
    cell = ws.cell(row=row, column=start_col, value=text)
    cell.font = _FONT_SECTION
    cell.alignment = _ALIGN_LEFT
    for c in range(start_col, end_col + 1):
        ws.cell(row=row, column=c).border = _SECTION_BOTTOM_BORDER
    ws.row_dimensions[row].height = 24


def _prettify_header(col_name: str) -> str:
    return col_name.replace("_", " ").strip().title()


def _delta_status(delta: float | None, higher_is_better: bool) -> tuple[PatternFill, Font]:
    if delta is None or abs(delta) < 1e-9:
        return _FILL_CARD, _FONT_DATA
    improved = delta > 0 if higher_is_better else delta < 0
    return (_FILL_GOOD, _FONT_GOOD) if improved else (_FILL_CRIT, _FONT_CRIT)


# ---------------------------------------------------------------------------
# Excel sheet builders
# ---------------------------------------------------------------------------
def _build_executive_summary_sheet(
    ws: Worksheet,
    summary: dict[str, Any],
    scorecard_dict: dict[str, Any],
    hub_lag_df: pd.DataFrame | None,
) -> None:
    ws.views.sheetView[0].showGridLines = False
    _configure_print(ws, landscape=True)

    latest_week = _to_date_str(summary.get("latest_week"))
    prev_week = _to_date_str(summary.get("previous_week"))
    total_all = _safe_int(summary.get("total_shipments_all_weeks"), _safe_int(summary.get("total_shipments")))

    # Determine banner width based on widest section (default 6 cols A-F)
    banner_end_col = 6
    if hub_lag_df is not None and not hub_lag_df.empty:
        banner_end_col = max(banner_end_col, len(hub_lag_df.columns))

    # Banner
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=banner_end_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=banner_end_col)
    title_cell = ws.cell(row=1, column=1, value="Carrier Operations KPI & Deviation Report")
    title_cell.font = _FONT_TITLE
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    subtitle_text = (
        f"Reporting Week: {latest_week}   |   Prior Week: {prev_week}   |   "
        f"Cumulative Clean Shipments: {total_all:,}"
    )
    sub_cell = ws.cell(row=2, column=1, value=subtitle_text)
    sub_cell.font = _FONT_SUBTITLE
    sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for c in range(1, banner_end_col + 1):
        ws.cell(row=1, column=c).fill = _FILL_NAVY
        ws.cell(row=2, column=c).fill = _FILL_SLATE
    ws.row_dimensions[1].height = 34
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    # --- Section 1: Weekly KPI Scorecard ---
    row = 4
    _write_section_title(ws, row, "1. Weekly KPI Scorecard", 1, 4)
    row += 1

    kpi_headers = ["Metric", "Current Week", "WoW Delta", "Status"]
    for idx, hdr in enumerate(kpi_headers, start=1):
        cell = ws.cell(row=row, column=idx, value=hdr)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = 22
    row += 1

    otd_pct = _safe_float(summary.get("otd_rate_pct"))
    otd_delta = _safe_float(summary.get("otd_delta_pp"))
    fa_pct = _safe_float(summary.get("first_attempt_success_pct"))
    avg_transit = _safe_float(summary.get("avg_transit_days"))
    transit_delta = _safe_float(summary.get("transit_delta_days"))
    p95_transit = _safe_float(summary.get("p95_transit_days"))
    avg_lag = _safe_float(summary.get("avg_injection_lag_hours"))
    lag_delta = _safe_float(summary.get("lag_delta_hours"))
    active_alerts = _safe_int(summary.get("active_alert_count"))
    critical_alerts = _safe_int(summary.get("critical_alert_count"))

    def _otd_status() -> tuple[str, PatternFill, Font]:
        if otd_pct is None:
            return "N/A", _FILL_CARD, _FONT_DATA
        if otd_pct < OTD_CRITICAL_THRESHOLD_PCT:
            return f"CRITICAL (<{OTD_CRITICAL_THRESHOLD_PCT:.0f}%)", _FILL_CRIT, _FONT_CRIT
        if otd_pct < OTD_WARNING_THRESHOLD_PCT:
            return f"WARNING (<{OTD_WARNING_THRESHOLD_PCT:.0f}%)", _FILL_WARN, _FONT_WARN
        return "ON TARGET", _FILL_GOOD, _FONT_GOOD

    def _lag_status() -> tuple[str, PatternFill, Font]:
        if avg_lag is None:
            return "N/A", _FILL_CARD, _FONT_DATA
        if avg_lag >= INJECTION_LAG_CRITICAL_HOURS:
            return f"CRITICAL (≥{INJECTION_LAG_CRITICAL_HOURS:.0f}h)", _FILL_CRIT, _FONT_CRIT
        if avg_lag >= INJECTION_LAG_THRESHOLD_HOURS:
            return f"WARNING (≥{INJECTION_LAG_THRESHOLD_HOURS:.0f}h)", _FILL_WARN, _FONT_WARN
        return "NORMAL", _FILL_GOOD, _FONT_GOOD

    otd_st, otd_fill, otd_font = _otd_status()
    lag_st, lag_fill, lag_font = _lag_status()
    otd_d_fill, otd_d_font = _delta_status(otd_delta, higher_is_better=True)
    tr_d_fill, tr_d_font = _delta_status(transit_delta, higher_is_better=False)
    lg_d_fill, lg_d_font = _delta_status(lag_delta, higher_is_better=False)

    kpi_rows: list[tuple[str, Any, str, str, PatternFill | None, Font | None, str, PatternFill, Font]] = [
        ("Total Shipments", _safe_int(summary.get("total_shipments")), "#,##0", "—", None, None, "Volume", _FILL_CARD, _FONT_DATA),
        ("Delivered", _safe_int(summary.get("delivered_count")), "#,##0", "—", None, None, "Completed", _FILL_CARD, _FONT_DATA),
        ("In Transit", _safe_int(summary.get("in_transit_count")), "#,##0", "—", None, None, "Open", _FILL_CARD, _FONT_DATA),
        ("Delayed", _safe_int(summary.get("delayed_count")), "#,##0", "—", None, None, "Monitor" if _safe_int(summary.get("delayed_count")) > 0 else "Clear", _FILL_WARN if _safe_int(summary.get("delayed_count")) > 0 else _FILL_GOOD, _FONT_WARN if _safe_int(summary.get("delayed_count")) > 0 else _FONT_GOOD),
        ("Lost Claims", _safe_int(summary.get("lost_claim_count")), "#,##0", "—", None, None, "Action Required" if _safe_int(summary.get("lost_claim_count")) > 0 else "Clear", _FILL_CRIT if _safe_int(summary.get("lost_claim_count")) > 0 else _FILL_GOOD, _FONT_CRIT if _safe_int(summary.get("lost_claim_count")) > 0 else _FONT_GOOD),
        ("On-Time Delivery (OTD %)", (otd_pct / 100.0) if otd_pct is not None else None, "0.0%", _fmt_delta(otd_delta, 2, " pp"), otd_d_fill, otd_d_font, otd_st, otd_fill, otd_font),
        ("First-Attempt Success %", (fa_pct / 100.0) if fa_pct is not None else None, "0.0%", "—", None, None, "Carrier KPI", _FILL_CARD, _FONT_DATA),
        ("Avg Transit Days", avg_transit, "0.00", _fmt_delta(transit_delta, 2, " d"), tr_d_fill, tr_d_font, "Speed", _FILL_CARD, _FONT_DATA),
        ("P95 Transit Days", p95_transit, "0.00", "—", None, None, "Tail Risk", _FILL_CARD, _FONT_DATA),
        ("Avg Injection Lag (hrs)", avg_lag, "0.00", _fmt_delta(lag_delta, 2, " h"), lg_d_fill, lg_d_font, lag_st, lag_fill, lag_font),
        ("Active Alerts", active_alerts, "#,##0", "—", None, None, "ALERTING" if active_alerts > 0 else "CLEAR", _FILL_WARN if active_alerts > 0 else _FILL_GOOD, _FONT_WARN if active_alerts > 0 else _FONT_GOOD),
        ("Critical Alerts", critical_alerts, "#,##0", "—", None, None, "ESCALATE" if critical_alerts > 0 else "CLEAR", _FILL_CRIT if critical_alerts > 0 else _FILL_GOOD, _FONT_CRIT if critical_alerts > 0 else _FONT_GOOD),
    ]

    for i, (label, val, num_fmt, delta_txt, d_fill, d_font, status_txt, st_fill, st_font) in enumerate(kpi_rows):
        base_fill = _FILL_ZEBRA if i % 2 == 1 else _FILL_WHITE

        c_lbl = ws.cell(row=row, column=1, value=label)
        c_lbl.font = _FONT_DATA_BOLD
        c_lbl.fill = base_fill
        c_lbl.alignment = _ALIGN_LEFT
        c_lbl.border = _CELL_BORDER

        c_val = ws.cell(row=row, column=2, value=_to_excel_value(val))
        c_val.font = _FONT_DATA_BOLD
        c_val.fill = base_fill
        c_val.alignment = _ALIGN_RIGHT
        c_val.number_format = num_fmt
        c_val.border = _CELL_BORDER

        c_delta = ws.cell(row=row, column=3, value=delta_txt)
        c_delta.font = d_font if d_font is not None else _FONT_DATA
        c_delta.fill = d_fill if d_fill is not None else base_fill
        c_delta.alignment = _ALIGN_CENTER
        c_delta.border = _CELL_BORDER

        c_status = ws.cell(row=row, column=4, value=status_txt)
        c_status.font = st_font
        c_status.fill = st_fill
        c_status.alignment = _ALIGN_CENTER
        c_status.border = _CELL_BORDER

        ws.row_dimensions[row].height = 20
        row += 1

    # --- Section 2: Data Quality Scorecard ---
    row += 1
    _write_section_title(ws, row, "2. Data Quality Gate Scorecard", 1, 4)
    row += 1

    dq_headers = ["Quality Metric", "Value", "Threshold / Target", "Status"]
    for idx, hdr in enumerate(dq_headers, start=1):
        cell = ws.cell(row=row, column=idx, value=hdr)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = 22
    row += 1

    def _pct_status(val: float, good_min: float = 98.0, warn_min: float = 95.0) -> tuple[str, PatternFill, Font]:
        if val >= good_min:
            return "PASS", _FILL_GOOD, _FONT_GOOD
        if val >= warn_min:
            return "WATCH", _FILL_WARN, _FONT_WARN
        return "ACTION", _FILL_CRIT, _FONT_CRIT

    dq_rows = [
        ("Total Raw Rows", scorecard_dict["total_rows"], "#,##0", "Ingested", "INFO", _FILL_CARD, _FONT_DATA),
        ("Clean Rows (Passed Gate)", scorecard_dict["clean_row_count"], "#,##0", "Promoted", "PASS", _FILL_GOOD, _FONT_GOOD),
        (
            "Quarantined Rows (Rejected)",
            scorecard_dict["quarantined_row_count"],
            "#,##0",
            "0 ideal",
            "REVIEW" if scorecard_dict["quarantined_row_count"] > 0 else "PASS",
            _FILL_WARN if scorecard_dict["quarantined_row_count"] > 0 else _FILL_GOOD,
            _FONT_WARN if scorecard_dict["quarantined_row_count"] > 0 else _FONT_GOOD,
        ),
        ("Completeness %", scorecard_dict["completeness_pct"] / 100.0, "0.00%", "≥ 98.0%", *_pct_status(scorecard_dict["completeness_pct"])),
        ("Validity %", scorecard_dict["validity_pct"] / 100.0, "0.00%", "≥ 98.0%", *_pct_status(scorecard_dict["validity_pct"])),
        ("Uniqueness %", scorecard_dict["uniqueness_pct"] / 100.0, "0.00%", "≥ 99.0%", *_pct_status(scorecard_dict["uniqueness_pct"], good_min=99.0, warn_min=97.0)),
    ]

    for i, (label, val, num_fmt, target_txt, st_txt, st_fill, st_font) in enumerate(dq_rows):
        base_fill = _FILL_ZEBRA if i % 2 == 1 else _FILL_WHITE

        c1 = ws.cell(row=row, column=1, value=label)
        c1.font = _FONT_DATA_BOLD
        c1.fill = base_fill
        c1.alignment = _ALIGN_LEFT
        c1.border = _CELL_BORDER

        c2 = ws.cell(row=row, column=2, value=_to_excel_value(val))
        c2.font = _FONT_DATA_BOLD
        c2.fill = base_fill
        c2.alignment = _ALIGN_RIGHT
        c2.number_format = num_fmt
        c2.border = _CELL_BORDER

        c3 = ws.cell(row=row, column=3, value=target_txt)
        c3.font = _FONT_MUTED
        c3.fill = base_fill
        c3.alignment = _ALIGN_CENTER
        c3.border = _CELL_BORDER

        c4 = ws.cell(row=row, column=4, value=st_txt)
        c4.font = st_font
        c4.fill = st_fill
        c4.alignment = _ALIGN_CENTER
        c4.border = _CELL_BORDER

        ws.row_dimensions[row].height = 20
        row += 1

    # --- Defect Breakdown sub-table ---
    row += 1
    _write_section_title(ws, row, "3. Defect Breakdown by Failure Reason", 1, 4)
    row += 1

    defect_headers = ["Failure Reason", "Defect Count", "% of Quarantined", "% of Total Rows"]
    for idx, hdr in enumerate(defect_headers, start=1):
        cell = ws.cell(row=row, column=idx, value=hdr)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = 22
    row += 1

    defects = sorted(
        scorecard_dict["defect_breakdown"].items(),
        key=lambda item: (-item[1], item[0]),
    )
    quarantined_total = scorecard_dict["quarantined_row_count"]
    raw_total = scorecard_dict["total_rows"]

    if not defects:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=4)
        c_empty = ws.cell(row=row, column=1, value="No data quality defects detected.")
        c_empty.font = _FONT_GOOD
        c_empty.fill = _FILL_GOOD
        c_empty.alignment = _ALIGN_CENTER
        for c in range(1, 5):
            ws.cell(row=row, column=c).border = _CELL_BORDER
        ws.row_dimensions[row].height = 20
        row += 1
    else:
        for i, (reason, count) in enumerate(defects):
            base_fill = _FILL_ZEBRA if i % 2 == 1 else _FILL_WHITE

            c1 = ws.cell(row=row, column=1, value=_to_excel_value(reason))
            c1.font = _FONT_DATA
            c1.fill = base_fill
            c1.alignment = _ALIGN_LEFT
            c1.border = _CELL_BORDER

            c2 = ws.cell(row=row, column=2, value=int(count))
            c2.font = _FONT_DATA
            c2.fill = base_fill
            c2.alignment = _ALIGN_RIGHT
            c2.number_format = "#,##0"
            c2.border = _CELL_BORDER

            pct_q = (count / quarantined_total) if quarantined_total > 0 else 0.0
            c3 = ws.cell(row=row, column=3, value=pct_q)
            c3.font = _FONT_DATA
            c3.fill = base_fill
            c3.alignment = _ALIGN_RIGHT
            c3.number_format = "0.0%"
            c3.border = _CELL_BORDER

            pct_t = (count / raw_total) if raw_total > 0 else 0.0
            c4 = ws.cell(row=row, column=4, value=pct_t)
            c4.font = _FONT_DATA
            c4.fill = base_fill
            c4.alignment = _ALIGN_RIGHT
            c4.number_format = "0.00%"
            c4.border = _CELL_BORDER

            ws.row_dimensions[row].height = 19
            row += 1

    # --- Optional Section 4: Hub Injection Lag Summary ---
    if hub_lag_df is not None and not hub_lag_df.empty:
        row += 1
        cols = list(hub_lag_df.columns)
        end_col = len(cols)
        _write_section_title(ws, row, "4. Hub Injection Lag Summary", 1, end_col)
        row += 1

        for c_idx, col_name in enumerate(cols, start=1):
            cell = ws.cell(row=row, column=c_idx, value=_prettify_header(str(col_name)))
            cell.font = _FONT_TBL_HDR
            cell.fill = _FILL_NAVY
            cell.alignment = _ALIGN_HEADER
            cell.border = _CELL_BORDER
        ws.row_dimensions[row].height = 24
        row += 1

        for r_idx, record in enumerate(hub_lag_df.to_dict(orient="records")):
            base_fill = _FILL_ZEBRA if r_idx % 2 == 1 else _FILL_WHITE
            for c_idx, col_name in enumerate(cols, start=1):
                col_lower = str(col_name).lower()
                raw_val = record.get(col_name)
                val = _to_excel_value(raw_val)
                cell = ws.cell(row=row, column=c_idx, value=val)
                cell.font = _FONT_DATA
                cell.fill = base_fill
                cell.border = _CELL_BORDER

                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell.alignment = _ALIGN_RIGHT
                    if "pct" in col_lower:
                        cell.value = val / 100.0
                        cell.number_format = "0.0%"
                    elif "rate" in col_lower:
                        cell.value = val / 100.0 if val > 1.0 else val
                        cell.number_format = "0.0%"
                    elif "count" in col_lower or "shipments" in col_lower or "volume" in col_lower:
                        cell.number_format = "#,##0"
                    elif "lag" in col_lower or "hour" in col_lower:
                        cell.number_format = "0.00"
                        if "delta" not in col_lower:
                            if val >= INJECTION_LAG_CRITICAL_HOURS:
                                cell.fill = _FILL_CRIT
                                cell.font = _FONT_CRIT
                            elif val >= INJECTION_LAG_THRESHOLD_HOURS:
                                cell.fill = _FILL_WARN
                                cell.font = _FONT_WARN
                    else:
                        cell.number_format = "0.00"
                else:
                    cell.alignment = _ALIGN_LEFT
            ws.row_dimensions[row].height = 19
            row += 1

    # Footer note
    row += 1
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=7)
    footer_cell = ws.cell(
        row=row,
        column=1,
        value="Generated automatically by Carrier Operations KPI & Deviation Monitor.",
    )
    footer_cell.font = _FONT_MUTED
    footer_cell.alignment = _ALIGN_LEFT
    ws.row_dimensions[row].height = 18

    _auto_fit_columns(
        ws,
        min_width=14,
        max_width=40,
        overrides={1: 30, 2: 16, 3: 18, 4: 22},
    )


def _build_alerts_sheet(ws: Worksheet, alerts_df: pd.DataFrame) -> None:
    _configure_print(ws, landscape=True)

    headers = [label for _, label in ALERT_COLUMNS]
    for c_idx, label in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=label)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[1].height = 26
    ws.freeze_panes = "A2"

    sorted_df = _sort_alerts(alerts_df)
    numeric_cols = {"current_value", "baseline_mean", "baseline_std", "threshold_value", "delta_value"}
    center_cols = {"week_start", "carrier_code", "direction", "lane", "severity"}

    if sorted_df.empty:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(ALERT_COLUMNS))
        msg_cell = ws.cell(
            row=2,
            column=1,
            value="No active deviations detected for this reporting week.",
        )
        msg_cell.font = _FONT_GOOD
        msg_cell.fill = _FILL_GOOD
        msg_cell.alignment = _ALIGN_CENTER
        for c_idx in range(1, len(ALERT_COLUMNS) + 1):
            ws.cell(row=2, column=c_idx).border = _CELL_BORDER
        ws.row_dimensions[2].height = 26
        ws.auto_filter.ref = f"A1:{get_column_letter(len(ALERT_COLUMNS))}1"
    else:
        for r_idx, record in enumerate(sorted_df.to_dict(orient="records"), start=2):
            severity = str(record.get("severity", "")).upper().strip()
            if severity == "CRITICAL":
                row_fill = _FILL_CRIT
                sev_font = _FONT_CRIT
            elif severity == "WARNING":
                row_fill = _FILL_WARN
                sev_font = _FONT_WARN
            else:
                row_fill = _FILL_ZEBRA if r_idx % 2 == 1 else _FILL_WHITE
                sev_font = _FONT_DATA_BOLD

            for c_idx, (col_key, _) in enumerate(ALERT_COLUMNS, start=1):
                raw_val = record.get(col_key)
                if col_key == "week_start":
                    val = _to_date_str(raw_val)
                else:
                    val = _to_excel_value(raw_val)

                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.fill = row_fill
                cell.border = _CELL_BORDER

                if col_key == "severity":
                    cell.font = sev_font
                    cell.alignment = _ALIGN_CENTER
                elif col_key in numeric_cols:
                    cell.font = _FONT_DATA
                    cell.alignment = _ALIGN_RIGHT
                    cell.number_format = "0.00"
                elif col_key == "recommended_action":
                    cell.font = _FONT_DATA
                    cell.alignment = _ALIGN_LEFT_WRAP
                elif col_key in center_cols:
                    cell.font = _FONT_DATA
                    cell.alignment = _ALIGN_CENTER
                else:
                    cell.font = _FONT_DATA
                    cell.alignment = _ALIGN_LEFT

            action_val = _to_excel_value(record.get("recommended_action"))
            action_text = "" if action_val is None else str(action_val)
            wrapped_lines = _estimate_wrapped_lines(action_text, chars_per_line=44)
            ws.row_dimensions[r_idx].height = max(24, wrapped_lines * 14.5 + 8)

        last_row = 1 + len(sorted_df)
        ws.auto_filter.ref = f"A1:{get_column_letter(len(ALERT_COLUMNS))}{last_row}"

    _auto_fit_columns(
        ws,
        min_width=11,
        max_width=42,
        overrides={14: 48},
    )


def _build_breakdown_sheet(ws: Worksheet, kpi_df: pd.DataFrame) -> None:
    _configure_print(ws, landscape=True)

    headers = [label for _, label in BREAKDOWN_COLUMNS]
    for c_idx, label in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx, value=label)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    count_cols = {"total_shipments", "delivered_count", "in_transit_count", "delayed_count", "lost_claim_count"}
    pct_cols = {"otd_rate_pct", "first_attempt_success_pct"}
    float_cols = {"avg_injection_lag_hours", "avg_transit_days", "p95_transit_days"}
    center_cols = {"week_start", "carrier_code", "direction", "lane"}

    if kpi_df is None or kpi_df.empty:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(BREAKDOWN_COLUMNS))
        empty_cell = ws.cell(row=2, column=1, value="No KPI breakdown data available.")
        empty_cell.font = _FONT_MUTED
        empty_cell.alignment = _ALIGN_CENTER
        ws.row_dimensions[2].height = 24
        ws.auto_filter.ref = f"A1:{get_column_letter(len(BREAKDOWN_COLUMNS))}1"
        _auto_fit_columns(ws, min_width=12, max_width=24)
        return

    df = kpi_df.copy()
    sort_cols = [c for c in ("week_start", "carrier_code", "direction", "lane") if c in df.columns]
    if sort_cols:
        ascending = [c != "week_start" for c in sort_cols]
        df = df.sort_values(by=sort_cols, ascending=ascending, kind="mergesort")

    otd_col_idx = next(
        idx for idx, (key, _) in enumerate(BREAKDOWN_COLUMNS, start=1) if key == "otd_rate_pct"
    )
    otd_col_letter = get_column_letter(otd_col_idx)

    for r_idx, record in enumerate(df.to_dict(orient="records"), start=2):
        base_fill = _FILL_ZEBRA if r_idx % 2 == 1 else _FILL_WHITE
        for c_idx, (col_key, _) in enumerate(BREAKDOWN_COLUMNS, start=1):
            raw_val = record.get(col_key)
            if col_key == "week_start":
                val = _to_date_str(raw_val)
            elif col_key in pct_cols:
                num = _safe_float(raw_val)
                val = (num / 100.0) if num is not None else None
            elif col_key in count_cols:
                num = _safe_float(raw_val)
                val = int(round(num)) if num is not None else None
            elif col_key in float_cols:
                val = _safe_float(raw_val)
            else:
                val = _to_excel_value(raw_val)

            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = _FONT_DATA
            cell.fill = base_fill
            cell.border = _CELL_BORDER

            if col_key in count_cols:
                cell.alignment = _ALIGN_RIGHT
                cell.number_format = "#,##0"
            elif col_key in pct_cols:
                cell.alignment = _ALIGN_RIGHT
                cell.number_format = "0.0%"
                if col_key == "otd_rate_pct" and val is not None:
                    if val < OTD_CRITICAL_THRESHOLD_PCT / 100.0:
                        cell.fill = _FILL_CRIT
                        cell.font = _FONT_CRIT
                    elif val < OTD_WARNING_THRESHOLD_PCT / 100.0:
                        cell.fill = _FILL_WARN
                        cell.font = _FONT_WARN
            elif col_key in float_cols:
                cell.alignment = _ALIGN_RIGHT
                cell.number_format = "0.00"
            elif col_key in center_cols:
                cell.alignment = _ALIGN_CENTER
            else:
                cell.alignment = _ALIGN_LEFT
        ws.row_dimensions[r_idx].height = 19

    last_row = 1 + len(df)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(BREAKDOWN_COLUMNS))}{last_row}"

    # Also register dynamic Excel conditional formatting rules on OTD Rate %
    otd_range = f"{otd_col_letter}2:{otd_col_letter}{last_row}"
    ws.conditional_formatting.add(
        otd_range,
        CellIsRule(
            operator="lessThan",
            formula=[f"{OTD_CRITICAL_THRESHOLD_PCT / 100.0:.4f}"],
            stopIfTrue=True,
            fill=_FILL_CRIT,
            font=_FONT_CRIT,
        ),
    )
    ws.conditional_formatting.add(
        otd_range,
        CellIsRule(
            operator="lessThan",
            formula=[f"{OTD_WARNING_THRESHOLD_PCT / 100.0:.4f}"],
            fill=_FILL_WARN,
            font=_FONT_WARN,
        ),
    )

    _auto_fit_columns(ws, min_width=12, max_width=24)


def _derive_lane(record: dict[str, Any]) -> Any:
    lane = record.get("lane")
    if lane is not None and str(lane).strip() and str(lane).lower() != "nan":
        return lane
    origin = record.get("origin_country")
    dest = record.get("destination_country")
    if origin is not None and dest is not None:
        o_str = str(origin).strip()
        d_str = str(dest).strip()
        if o_str and d_str and o_str.lower() != "nan" and d_str.lower() != "nan":
            return f"{o_str}-{d_str}"
    return None


def _build_logs_sheet(
    ws: Worksheet,
    claims_df: pd.DataFrame,
    quarantine_df: pd.DataFrame,
) -> None:
    _configure_print(ws, landscape=True)

    max_cols = max(len(CLAIMS_COLUMNS), len(QUARANTINE_COLUMNS))
    row = 1

    # --- Section A: Lost Claims Parcels ---
    _write_section_title(ws, row, "Section A: Lost Claims Parcels", 1, len(CLAIMS_COLUMNS))
    row += 1

    for c_idx, (_, label) in enumerate(CLAIMS_COLUMNS, start=1):
        cell = ws.cell(row=row, column=c_idx, value=label)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = 24
    row += 1

    if claims_df is None or claims_df.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(CLAIMS_COLUMNS))
        c_empty = ws.cell(row=row, column=1, value="No lost claim parcels recorded.")
        c_empty.font = _FONT_GOOD
        c_empty.fill = _FILL_GOOD
        c_empty.alignment = _ALIGN_CENTER
        for c_idx in range(1, len(CLAIMS_COLUMNS) + 1):
            ws.cell(row=row, column=c_idx).border = _CELL_BORDER
        ws.row_dimensions[row].height = 22
        row += 1
    else:
        for r_idx, record in enumerate(claims_df.to_dict(orient="records")):
            base_fill = _FILL_ZEBRA if r_idx % 2 == 1 else _FILL_WHITE
            for c_idx, (col_key, _) in enumerate(CLAIMS_COLUMNS, start=1):
                raw_val = _derive_lane(record) if col_key == "lane" else record.get(col_key)
                val = _to_excel_value(raw_val)
                cell = ws.cell(row=row, column=c_idx, value=val)
                cell.font = _FONT_DATA
                cell.fill = base_fill
                cell.border = _CELL_BORDER

                if col_key == "promised_sla_days":
                    cell.alignment = _ALIGN_RIGHT
                    cell.number_format = "#,##0"
                elif col_key == "weight_kg":
                    cell.alignment = _ALIGN_RIGHT
                    cell.number_format = "0.00"
                elif col_key in {"carrier_code", "direction", "lane", "hub_code"}:
                    cell.alignment = _ALIGN_CENTER
                elif col_key == "pallet_injected_at":
                    cell.alignment = _ALIGN_CENTER
                    if isinstance(val, datetime):
                        cell.number_format = "yyyy-mm-dd hh:mm"
                else:
                    cell.alignment = _ALIGN_LEFT
            ws.row_dimensions[row].height = 19
            row += 1

    # Spacer rows
    row += 2

    # --- Section B: Quarantined Data Defects ---
    _write_section_title(ws, row, "Section B: Quarantined Data Defects", 1, len(QUARANTINE_COLUMNS))
    row += 1

    for c_idx, (_, label) in enumerate(QUARANTINE_COLUMNS, start=1):
        cell = ws.cell(row=row, column=c_idx, value=label)
        cell.font = _FONT_TBL_HDR
        cell.fill = _FILL_NAVY
        cell.alignment = _ALIGN_HEADER
        cell.border = _CELL_BORDER
    ws.row_dimensions[row].height = 24
    row += 1

    if quarantine_df is None or quarantine_df.empty:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=len(QUARANTINE_COLUMNS))
        c_empty = ws.cell(row=row, column=1, value="No quarantined data defects recorded.")
        c_empty.font = _FONT_GOOD
        c_empty.fill = _FILL_GOOD
        c_empty.alignment = _ALIGN_CENTER
        for c_idx in range(1, len(QUARANTINE_COLUMNS) + 1):
            ws.cell(row=row, column=c_idx).border = _CELL_BORDER
        ws.row_dimensions[row].height = 22
        row += 1
    else:
        for r_idx, record in enumerate(quarantine_df.to_dict(orient="records")):
            base_fill = _FILL_ZEBRA if r_idx % 2 == 1 else _FILL_WHITE
            for c_idx, (col_key, _) in enumerate(QUARANTINE_COLUMNS, start=1):
                val = _to_excel_value(record.get(col_key))
                cell = ws.cell(row=row, column=c_idx, value=val)
                cell.font = _FONT_DATA
                cell.fill = base_fill
                cell.border = _CELL_BORDER

                if col_key == "weight_kg":
                    cell.alignment = _ALIGN_RIGHT
                    cell.number_format = "0.00"
                elif col_key == "failure_reason":
                    cell.fill = _FILL_CRIT
                    cell.font = _FONT_CRIT
                    cell.alignment = _ALIGN_LEFT_WRAP
                elif col_key in {"carrier_code", "direction", "origin_country", "destination_country"}:
                    cell.alignment = _ALIGN_CENTER
                elif col_key == "pallet_injected_at":
                    cell.alignment = _ALIGN_CENTER
                    if isinstance(val, datetime):
                        cell.number_format = "yyyy-mm-dd hh:mm"
                else:
                    cell.alignment = _ALIGN_LEFT
            ws.row_dimensions[row].height = 20
            row += 1

    _auto_fit_columns(
        ws,
        min_width=13,
        max_width=36,
        overrides={max_cols: 34},
    )


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------
def export_excel_report(
    output_path: Path | str,
    summary: dict[str, Any],
    scorecard: Any,
    kpi_df: pd.DataFrame,
    alerts_df: pd.DataFrame,
    claims_df: pd.DataFrame,
    quarantine_df: pd.DataFrame,
    hub_lag_df: pd.DataFrame | None = None,
) -> Path:
    """Export an executive-ready 4-tab Excel workbook."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    scorecard_dict = _scorecard_to_dict(scorecard)
    wb = Workbook()

    # Tab 1: Executive Summary
    ws_exec = wb.active
    assert ws_exec is not None
    ws_exec.title = SHEET_EXEC_SUMMARY
    _build_executive_summary_sheet(ws_exec, summary, scorecard_dict, hub_lag_df)

    # Tab 2: Deviation Alerts
    ws_alerts = wb.create_sheet(title=SHEET_ALERTS)
    _build_alerts_sheet(ws_alerts, alerts_df)

    # Tab 3: Carrier × Lane Breakdown
    ws_breakdown = wb.create_sheet(title=SHEET_BREAKDOWN)
    _build_breakdown_sheet(ws_breakdown, kpi_df)

    # Tab 4: Claims & Quarantine Log
    ws_logs = wb.create_sheet(title=SHEET_LOGS)
    _build_logs_sheet(ws_logs, claims_df, quarantine_df)

    wb.save(path)
    return path


def export_markdown_digest(
    output_path: Path | str,
    summary: dict[str, Any],
    scorecard: Any,
    alerts_df: pd.DataFrame,
) -> Path:
    """Export a concise 1-page Markdown digest suitable for Slack or email."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    sc = _scorecard_to_dict(scorecard)
    latest_week = _to_date_str(summary.get("latest_week"))
    prev_week = _to_date_str(summary.get("previous_week"))
    sorted_alerts = _sort_alerts(alerts_df)
    top_alerts = sorted_alerts.head(3)

    active_count = _safe_int(summary.get("active_alert_count"), len(sorted_alerts))
    critical_count = _safe_int(
        summary.get("critical_alert_count"),
        int((sorted_alerts["severity"].astype(str).str.upper() == "CRITICAL").sum())
        if not sorted_alerts.empty and "severity" in sorted_alerts.columns
        else 0,
    )

    lines: list[str] = [
        "# Weekly Carrier Operations KPI & Deviation Digest",
        "",
        f"**Reporting Week:** {latest_week} | **Prior Week:** {prev_week} | "
        f"**Active Alerts:** {active_count} ({critical_count} Critical)",
        "",
        "## Executive KPI Snapshot",
        "",
        "| KPI | Current Week | WoW Delta |",
        "| --- | ---: | ---: |",
        f"| Total Shipments | {_fmt_int(summary.get('total_shipments'))} | — |",
        f"| Delivered | {_fmt_int(summary.get('delivered_count'))} | — |",
        f"| OTD Rate | {_fmt_num(summary.get('otd_rate_pct'), 1, '%')} | {_fmt_delta(summary.get('otd_delta_pp'), 2, ' pp')} |",
        f"| First-Attempt Success | {_fmt_num(summary.get('first_attempt_success_pct'), 1, '%')} | — |",
        f"| Avg Transit Days | {_fmt_num(summary.get('avg_transit_days'), 2, ' d')} | {_fmt_delta(summary.get('transit_delta_days'), 2, ' d')} |",
        f"| P95 Transit Days | {_fmt_num(summary.get('p95_transit_days'), 2, ' d')} | — |",
        f"| Avg Injection Lag | {_fmt_num(summary.get('avg_injection_lag_hours'), 2, ' h')} | {_fmt_delta(summary.get('lag_delta_hours'), 2, ' h')} |",
        f"| Delayed | {_fmt_int(summary.get('delayed_count'))} | — |",
        f"| Lost Claims | {_fmt_int(summary.get('lost_claim_count'))} | — |",
        "",
        "## Top 3 Deviations Requiring Immediate Follow-Up",
        "",
    ]

    if top_alerts.empty:
        lines.append("✅ No active deviations detected for this reporting week.")
        lines.append("")
    else:
        for idx, row in enumerate(top_alerts.to_dict(orient="records"), start=1):
            severity = str(row.get("severity", "INFO")).upper().strip()
            badge = "🔴 **CRITICAL**" if severity == "CRITICAL" else "🟡 **WARNING**" if severity == "WARNING" else f"🔵 **{severity}**"
            metric_label, val_unit, delta_unit = _humanize_metric(row.get("metric_name", "N/A"))
            carrier = row.get("carrier_code", "N/A")
            lane = row.get("lane", "N/A")
            direction = _humanize_direction(row.get("direction", "N/A"))
            current = _fmt_metric_val(row.get("current_value"), val_unit)
            baseline = _fmt_metric_val(row.get("baseline_mean"), val_unit)
            delta_str = _fmt_delta(row.get("delta_value"), 2, delta_unit)
            owner = row.get("owner_category", "Unassigned")
            action = row.get("recommended_action", "Review carrier performance.")
            lines.extend([
                f"{idx}. {badge} — **{carrier}** | {lane} ({direction})",
                f"   - **{metric_label}:** **{current}** vs {baseline} (Δ {delta_str})",
                f"   - **Owner:** {owner}",
                f"   - **Action:** {action}",
                "",
            ])
        if len(sorted_alerts) > 3:
            lines.append(
                f"*Showing top 3 of {len(sorted_alerts)} active deviations. "
                "See the Excel workbook for the complete alert register.*"
            )
            lines.append("")

    lines.extend([
        "## Data Quality Scorecard",
        "",
        "| Metric | Value |",
        "| --- | ---: |",
        f"| Total Raw Rows | {sc['total_rows']:,} |",
        f"| Clean Rows | {sc['clean_row_count']:,} |",
        f"| Quarantined Rows | {sc['quarantined_row_count']:,} |",
        f"| Completeness % | {sc['completeness_pct']:.2f}% |",
        f"| Validity % | {sc['validity_pct']:.2f}% |",
        f"| Uniqueness % | {sc['uniqueness_pct']:.2f}% |",
        "",
        "**Top Defect Types:**",
    ])

    top_defects = sorted(sc["defect_breakdown"].items(), key=lambda x: (-x[1], x[0]))[:5]
    if not top_defects:
        lines.append("- None — all records passed data quality checks.")
    else:
        for reason, count in top_defects:
            lines.append(f"- `{reason}`: {count:,}")

    lines.append("")
    path.write_text("\n".join(lines), encoding="utf-8")
    return path


def export_html_digest(
    output_path: Path | str,
    summary: dict[str, Any],
    scorecard: Any,
    alerts_df: pd.DataFrame,
) -> Path:
    """Export a clean, standalone, email-friendly HTML digest with inline CSS."""
    path = Path(output_path)
    path.parent.mkdir(parents=True, exist_ok=True)

    sc = _scorecard_to_dict(scorecard)
    latest_week = html.escape(_to_date_str(summary.get("latest_week")), quote=True)
    prev_week = html.escape(_to_date_str(summary.get("previous_week")), quote=True)
    sorted_alerts = _sort_alerts(alerts_df)
    top_alerts = sorted_alerts.head(3)

    active_count = _safe_int(summary.get("active_alert_count"), len(sorted_alerts))
    critical_count = _safe_int(
        summary.get("critical_alert_count"),
        int((sorted_alerts["severity"].astype(str).str.upper() == "CRITICAL").sum())
        if not sorted_alerts.empty and "severity" in sorted_alerts.columns
        else 0,
    )

    def _delta_span(val: Any, unit: str, higher_is_better: bool) -> str:
        num = _safe_float(val)
        txt = html.escape(_fmt_delta(val, 2, unit), quote=True)
        if num is None or abs(num) < 1e-9:
            return f'<span style="color:#6E685C;">{txt}</span>'
        good = num > 0 if higher_is_better else num < 0
        color = "#2F4529" if good else "#9B411C"
        return f'<span style="color:{color};font-weight:bold;">{txt}</span>'

    def _kpi_card(label: str, value: str, sub: str) -> str:
        return (
            '<td class="kpi-cell" style="width:25%;padding:6px;vertical-align:top;box-sizing:border-box;">'
            '<div style="background:#F1ECE0;border:1px solid #DFD7C4;border-radius:12px;'
            'padding:14px 12px;text-align:center;">'
            f'<div style="font-size:10px;color:#6E685C;text-transform:uppercase;'
            f'letter-spacing:0.9px;margin-bottom:4px;">{html.escape(label, quote=True)}</div>'
            f'<div style="font-family:Georgia,serif;font-size:22px;font-weight:bold;color:#23211D;">{html.escape(value, quote=True)}</div>'
            f'<div style="font-size:11px;margin-top:4px;">{sub}</div>'
            "</div></td>"
        )

    cards_row_1 = "".join([
        _kpi_card("Shipments", _fmt_int(summary.get("total_shipments")), '<span style="color:#6E685C;">Reporting week</span>'),
        _kpi_card("OTD Rate", _fmt_num(summary.get("otd_rate_pct"), 1, "%"), _delta_span(summary.get("otd_delta_pp"), " pp", True)),
        _kpi_card("Avg Transit", _fmt_num(summary.get("avg_transit_days"), 2, " d"), _delta_span(summary.get("transit_delta_days"), " d", False)),
        _kpi_card("Avg Inj. Lag", _fmt_num(summary.get("avg_injection_lag_hours"), 2, " h"), _delta_span(summary.get("lag_delta_hours"), " h", False)),
    ])
    cards_row_2 = "".join([
        _kpi_card("First-Attempt", _fmt_num(summary.get("first_attempt_success_pct"), 1, "%"), '<span style="color:#6E685C;">Delivered 1st try</span>'),
        _kpi_card("P95 Transit", _fmt_num(summary.get("p95_transit_days"), 2, " d"), '<span style="color:#6E685C;">Tail latency</span>'),
        _kpi_card("Lost Claims", _fmt_int(summary.get("lost_claim_count")), '<span style="color:#6E685C;">Open claims</span>'),
        _kpi_card(
            "Active Alerts",
            f"{active_count:,}",
            f'<span style="color:{"#9B411C" if critical_count > 0 else "#2F4529"};font-weight:bold;">{critical_count:,} critical</span>',
        ),
    ])

    if top_alerts.empty:
        alerts_html = (
            '<div style="background:#E8EFE5;border:1px solid #B7C9AF;color:#2F4529;'
            'padding:12px 16px;border-radius:10px;font-weight:bold;">'
            "No active deviations detected for this reporting week."
            "</div>"
        )
    else:
        alert_items: list[str] = []
        for row in top_alerts.to_dict(orient="records"):
            sev = str(row.get("severity", "INFO")).upper().strip()
            if sev == "CRITICAL":
                badge_bg, badge_fg, border_c = "F8E4DB", "9B411C", "#E2B5A2"
            elif sev == "WARNING":
                badge_bg, badge_fg, border_c = "FBF0DC", "A8611B", "#E8CC9E"
            else:
                badge_bg, badge_fg, border_c = "E8EFE5", "2F4529", "#B7C9AF"

            metric_label, val_unit, delta_unit = _humanize_metric(row.get("metric_name", "N/A"))
            carrier = html.escape(str(row.get("carrier_code", "N/A")), quote=True)
            lane = html.escape(str(row.get("lane", "N/A")), quote=True)
            direction = html.escape(_humanize_direction(row.get("direction", "N/A")), quote=True)
            metric = html.escape(metric_label, quote=True)
            current = html.escape(_fmt_metric_val(row.get("current_value"), val_unit), quote=True)
            baseline = html.escape(_fmt_metric_val(row.get("baseline_mean"), val_unit), quote=True)
            delta = html.escape(_fmt_delta(row.get("delta_value"), 2, delta_unit), quote=True)
            owner = html.escape(str(row.get("owner_category", "Unassigned")), quote=True)
            action = html.escape(str(row.get("recommended_action", "Review carrier performance.")), quote=True)
            sev_esc = html.escape(sev, quote=True)

            alert_items.append(
                f'<div style="background:#FFFDF8;border:1px solid {border_c};border-left:5px solid #{badge_fg};'
                'border-radius:10px;padding:12px 15px;margin-bottom:10px;">'
                '<div style="margin-bottom:6px;">'
                f'<span style="display:inline-block;background:#{badge_bg};color:#{badge_fg};'
                f'font-size:10px;font-weight:bold;letter-spacing:0.6px;padding:2px 9px;border-radius:999px;margin-right:8px;">{sev_esc}</span>'
                f'<strong style="font-family:Georgia,serif;color:#23211D;font-size:15px;">{carrier} &middot; {lane}</strong>'
                f' <span style="color:#6E685C;font-size:12px;">({direction})</span>'
                "</div>"
                f'<div style="font-size:13px;color:#34302A;margin-bottom:4px;">'
                f'<strong>{metric}:</strong> <strong>{current}</strong> vs {baseline} '
                f'(&Delta; {delta}) &nbsp;|&nbsp; '
                f'<strong>Owner:</strong> {owner}</div>'
                f'<div style="font-size:12px;color:#5C564B;"><strong>Recommended Action:</strong> {action}</div>'
                "</div>"
            )
        if len(sorted_alerts) > 3:
            remaining_df = sorted_alerts.iloc[3:]
            rem_parts: list[str] = []
            if "severity" in remaining_df.columns:
                rem_sevs = remaining_df["severity"].astype(str).str.upper().str.strip()
                rem_crit = int((rem_sevs == "CRITICAL").sum())
                rem_warn = int((rem_sevs == "WARNING").sum())
                rem_info = int((rem_sevs == "INFO").sum())
                rem_other = len(remaining_df) - rem_crit - rem_warn - rem_info
                if rem_crit > 0:
                    rem_parts.append(f"{rem_crit} critical")
                if rem_warn > 0:
                    rem_parts.append(f"{rem_warn} warning")
                if rem_info > 0:
                    rem_parts.append(f"{rem_info} info")
                if rem_other > 0:
                    rem_parts.append(f"{rem_other} other")
            rem_breakdown = f" ({', '.join(rem_parts)} remaining)" if rem_parts else ""
            alert_items.append(
                f'<p style="font-size:12px;color:#6E685C;font-style:italic;margin:6px 0 0;">'
                f"Showing top 3 of {len(sorted_alerts)} active deviations{rem_breakdown}. "
                "See the Excel workbook for the complete register.</p>"
            )
        alerts_html = "".join(alert_items)

    top_defects = sorted(sc["defect_breakdown"].items(), key=lambda x: (-x[1], x[0]))[:5]
    if not top_defects:
        defects_html = (
            '<div style="background:#E8EFE5;border:1px solid #B7C9AF;color:#2F4529;'
            'padding:8px 12px;border-radius:8px;font-size:12px;">'
            "No data quality defects detected."
            "</div>"
        )
    else:
        defect_rows: list[str] = []
        for idx in range(0, len(top_defects), 2):
            row_cells: list[str] = []
            for reason, count in top_defects[idx : idx + 2]:
                label_esc = html.escape(_humanize_defect(reason), quote=True)
                row_cells.append(
                    '<td class="defect-cell" style="width:50%;padding:4px 5px;vertical-align:top;box-sizing:border-box;">'
                    '<div style="background:#F1ECE0;border:1px solid #DFD7C4;border-radius:8px;'
                    'padding:7px 11px;font-size:12px;color:#34302A;">'
                    f'{label_esc}: <strong style="color:#23211D;">{count:,}</strong>'
                    "</div></td>"
                )
            if len(row_cells) == 1:
                row_cells.append(
                    '<td class="defect-cell" style="width:50%;padding:4px 5px;box-sizing:border-box;"></td>'
                )
            defect_rows.append(f"<tr>{''.join(row_cells)}</tr>")
        defects_html = (
            '<table role="presentation" style="width:100%;border-collapse:collapse;margin:6px 0 0;">'
            f"{''.join(defect_rows)}"
            "</table>"
        )

    doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Weekly Carrier Operations Digest &mdash; {latest_week}</title>
  <style>
    @media (max-width: 600px) {{
      body {{ padding: 12px !important; }}
      .card-pad {{ padding: 16px !important; }}
      .kpi-row {{ font-size: 0 !important; }}
      .kpi-cell {{ display: inline-block !important; width: 50% !important; box-sizing: border-box !important; }}
      .defect-cell {{ display: block !important; width: 100% !important; box-sizing: border-box !important; }}
      .dq-table {{ font-size: 11px !important; }}
      .dq-table th, .dq-table td {{ padding: 6px 5px !important; }}
    }}
  </style>
</head>
<body style="margin:0;padding:24px;background:#EDE6D6;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Arial,sans-serif;color:#23211D;">
  <table role="presentation" style="width:100%;max-width:780px;margin:0 auto;border-collapse:collapse;background:#FAF7F0;border:1px solid #DFD7C4;border-radius:18px;overflow:hidden;">
    <tr>
      <td style="height:4px;background:#9B411C;font-size:0;line-height:0;">&nbsp;</td>
    </tr>
    <tr>
      <td class="card-pad" style="background:#2F4529;padding:24px 28px;color:#FAF6EE;">
        <div style="font-size:10px;letter-spacing:1.2px;text-transform:uppercase;color:#B8C7AF;margin-bottom:6px;">CARRIER OPS &middot; WEEKLY BRIEF</div>
        <div style="font-family:Georgia,serif;font-size:24px;font-weight:normal;margin-bottom:6px;">Carrier Operations <em>KPI &amp; Deviation Digest</em></div>
        <div style="font-size:12px;color:#D7DFD1;">Reporting Week: <strong>{latest_week}</strong> &nbsp;|&nbsp; Prior Week: {prev_week} &nbsp;|&nbsp; Active Alerts: {active_count} ({critical_count} Critical)</div>
      </td>
    </tr>
    <tr>
      <td class="card-pad" style="padding:22px 28px;">
        <h2 style="font-family:Georgia,serif;font-size:17px;font-weight:normal;color:#23211D;border-bottom:1px solid #DFD7C4;padding-bottom:6px;margin:0 0 12px;">Executive KPI Snapshot</h2>
        <table role="presentation" style="width:100%;border-collapse:collapse;margin-bottom:18px;">
          <tr class="kpi-row">{cards_row_1}</tr>
          <tr class="kpi-row">{cards_row_2}</tr>
        </table>

        <h2 style="font-family:Georgia,serif;font-size:17px;font-weight:normal;color:#23211D;border-bottom:1px solid #DFD7C4;padding-bottom:6px;margin:18px 0 12px;">Top 3 Deviations Requiring Immediate Follow-Up</h2>
        {alerts_html}

        <h2 style="font-family:Georgia,serif;font-size:17px;font-weight:normal;color:#23211D;border-bottom:1px solid #DFD7C4;padding-bottom:6px;margin:20px 0 12px;">Data Quality Scorecard</h2>
        <table role="presentation" class="dq-table" style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:12px;">
          <tr style="background:#2F4529;color:#FAF6EE;">
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Total Raw</th>
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Clean</th>
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Quarantined</th>
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Completeness</th>
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Validity</th>
            <th style="padding:8px 10px;text-align:left;border:1px solid #DFD7C4;">Uniqueness</th>
          </tr>
          <tr style="background:#FFFDF8;">
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['total_rows']:,}</td>
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['clean_row_count']:,}</td>
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['quarantined_row_count']:,}</td>
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['completeness_pct']:.2f}%</td>
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['validity_pct']:.2f}%</td>
            <td style="padding:8px 10px;border:1px solid #DFD7C4;">{sc['uniqueness_pct']:.2f}%</td>
          </tr>
        </table>
        <div style="font-size:13px;">
          <strong>Top Defect Types:</strong>
          {defects_html}
        </div>
      </td>
    </tr>
    <tr>
      <td class="card-pad" style="background:#F1ECE0;padding:13px 28px;font-size:11px;color:#6E685C;border-top:1px solid #DFD7C4;">
        Generated automatically by Carrier Operations KPI &amp; Deviation Monitor.
      </td>
    </tr>
  </table>
</body>
</html>
"""
    path.write_text(doc, encoding="utf-8")
    return path
