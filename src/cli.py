"""One-command CLI pipeline for carrier KPI calculation, alerting, and reporting."""

from __future__ import annotations

import argparse
import csv
import sys
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

import duckdb
import pandas as pd

from src.config import (
    DEFAULT_DB_PATH,
    DEFAULT_DIGEST_HTML,
    DEFAULT_DIGEST_MD,
    DEFAULT_EXCEL_REPORT,
    DEFAULT_RAW_CSV,
)
from src.kpi_engine import run_kpi_engine
from src.quality_checks import SchemaError
from src.report_exporter import (
    export_excel_report,
    export_html_digest,
    export_markdown_digest,
)


def _field(obj: Any, key: str, default: Any = None) -> Any:
    """Read a field from either a mapping or an object attribute."""
    if isinstance(obj, Mapping):
        return obj.get(key, default)
    return getattr(obj, key, default)


def _is_missing(value: Any) -> bool:
    """Return True if value is None or NaN/NA."""
    if value is None:
        return True
    try:
        return bool(pd.isna(value))
    except (TypeError, ValueError):
        return False


def _fmt_int(value: Any) -> str:
    return "N/A" if _is_missing(value) else f"{int(value):,}"


def _fmt_float(value: Any, precision: int = 2, suffix: str = "", signed: bool = False) -> str:
    if _is_missing(value):
        return "N/A"
    sign = "+" if signed else ""
    return f"{float(value):{sign}.{precision}f}{suffix}"


def _format_top_alerts(alerts_df: Any, limit: int = 3) -> list[str]:
    """Extract up to `limit` concise single-line descriptions of the top alerts."""
    if alerts_df is None or not isinstance(alerts_df, pd.DataFrame) or alerts_df.empty:
        return ["  (none)"]

    df = alerts_df.copy()
    severity_rank = {"CRITICAL": 0, "WARNING": 1, "INFO": 2}
    if "severity" in df.columns:
        df["_sev_rank"] = (
            df["severity"].astype(str).str.upper().map(severity_rank).fillna(99).astype(int)
        )
    else:
        df["_sev_rank"] = 99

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

    lines: list[str] = []
    for _, row in df.head(limit).iterrows():
        severity = str(row.get("severity", "ALERT")).upper()

        scope_parts: list[str] = []
        for col in ("carrier_code", "lane", "hub_code"):
            val = row.get(col)
            if not _is_missing(val) and str(val).strip():
                scope_parts.append(str(val).strip())
        if "lane" not in row.index or _is_missing(row.get("lane")):
            origin = row.get("origin_country")
            dest = row.get("destination_country")
            if not _is_missing(origin) and not _is_missing(dest):
                scope_parts.append(f"{origin}->{dest}")
        scope = " | ".join(scope_parts) if scope_parts else "Network"

        detail = ""
        for col in (
            "message",
            "description",
            "summary",
            "deviation_reason",
            "metric_name",
            "alert_type",
        ):
            val = row.get(col)
            if not _is_missing(val) and str(val).strip():
                detail = str(val).strip()
                break

        owner = row.get("owner_category")
        if _is_missing(owner) or not str(owner).strip():
            owner = row.get("owner")
        owner_tag = (
            f" -> {str(owner).strip()}" if not _is_missing(owner) and str(owner).strip() else ""
        )

        if detail:
            lines.append(f"  - [{severity:<8}] {scope}: {detail}{owner_tag}")
        else:
            lines.append(f"  - [{severity:<8}] {scope}{owner_tag}")

    return lines


def _table_row(label: str, value: str, label_width: int = 24) -> str:
    return f"  {label:<{label_width}} {value}"


def build_parser() -> argparse.ArgumentParser:
    """Build the command-line argument parser."""
    parser = argparse.ArgumentParser(
        prog="python -m src.cli",
        description=(
            "Run the Automated Carrier Operations KPI, Data Quality Gate, "
            "Deviation Detection, and Reporting pipeline."
        ),
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=DEFAULT_RAW_CSV,
        help=f"Path to raw shipments CSV (default: {DEFAULT_RAW_CSV}).",
    )
    parser.add_argument(
        "--db-path",
        type=Path,
        default=DEFAULT_DB_PATH,
        help=f"Path to DuckDB warehouse file (default: {DEFAULT_DB_PATH}).",
    )
    parser.add_argument(
        "--excel-out",
        type=Path,
        default=DEFAULT_EXCEL_REPORT,
        help=f"Path to output Excel workbook (default: {DEFAULT_EXCEL_REPORT}).",
    )
    parser.add_argument(
        "--digest-md-out",
        type=Path,
        default=DEFAULT_DIGEST_MD,
        help=f"Path to output Markdown weekly digest (default: {DEFAULT_DIGEST_MD}).",
    )
    parser.add_argument(
        "--digest-html-out",
        type=Path,
        default=DEFAULT_DIGEST_HTML,
        help=f"Path to output HTML weekly digest (default: {DEFAULT_DIGEST_HTML}).",
    )
    parser.add_argument(
        "--skip-html",
        action="store_true",
        help="Skip generating the HTML weekly operations digest.",
    )
    return parser


def run_pipeline(
    input_path: Path,
    db_path: Path = DEFAULT_DB_PATH,
    excel_out: Path = DEFAULT_EXCEL_REPORT,
    digest_md_out: Path = DEFAULT_DIGEST_MD,
    digest_html_out: Path = DEFAULT_DIGEST_HTML,
    skip_html: bool = False,
) -> dict[str, Any]:
    """Execute the end-to-end KPI engine and export reports."""
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"Input CSV file not found: {input_path}")
    if not input_path.is_file():
        raise FileNotFoundError(f"Input path is not a file: {input_path}")

    db_path = Path(db_path)
    result = run_kpi_engine(input_path, db_path=db_path)

    scorecard = result["scorecard"]
    summary = result["summary"]
    kpi_df = result["kpi_df"]
    alerts_df = result["alerts_df"]
    claims_df = result["claims_df"]
    quarantine_df = result["quarantine_df"]
    hub_lag_df = result.get("hub_lag_df")

    excel_path = export_excel_report(
        excel_out,
        summary,
        scorecard,
        kpi_df,
        alerts_df,
        claims_df,
        quarantine_df,
        hub_lag_df=hub_lag_df,
    )
    digest_md_path = export_markdown_digest(
        digest_md_out,
        summary,
        scorecard,
        alerts_df,
    )
    digest_html_path: Path | None = None
    if not skip_html:
        digest_html_path = export_html_digest(
            digest_html_out,
            summary,
            scorecard,
            alerts_df,
        )

    return {
        "result": result,
        "outputs": {
            "input": input_path,
            "db": db_path,
            "excel": Path(excel_path),
            "digest_md": Path(digest_md_path),
            "digest_html": Path(digest_html_path) if digest_html_path is not None else None,
        },
    }


def format_summary(
    result: Mapping[str, Any],
    *,
    input_path: Path,
    db_path: Path,
    excel_path: Path,
    digest_md_path: Path,
    digest_html_path: Path | None,
) -> str:
    """Format an aligned executive summary table for terminal output."""
    scorecard = result["scorecard"]
    summary = result["summary"]
    alerts_df = result.get("alerts_df")

    latest_week = _field(summary, "latest_week", "N/A")
    previous_week = _field(summary, "previous_week")
    week_display = (
        f"{latest_week} (vs {previous_week})"
        if not _is_missing(previous_week)
        else str(latest_week)
    )

    otd_pct = _fmt_float(_field(summary, "otd_rate_pct"), precision=2, suffix="%")
    otd_delta = _field(summary, "otd_delta_pp")
    otd_display = (
        f"{otd_pct}  ({_fmt_float(otd_delta, precision=2, suffix=' pp WoW', signed=True)})"
        if not _is_missing(otd_delta)
        else otd_pct
    )

    active_alerts = _field(summary, "active_alert_count", 0) or 0
    critical_alerts = _field(summary, "critical_alert_count", 0) or 0
    warning_alerts = max(int(active_alerts) - int(critical_alerts), 0)

    rule = "=" * 72
    subrule = "-" * 72

    lines: list[str] = [
        rule,
        "  CARRIER OPERATIONS KPI & DEVIATION MONITOR - EXECUTIVE SUMMARY",
        rule,
        _table_row("Reporting Week", week_display),
        _table_row("Input CSV", str(input_path)),
        _table_row("DuckDB Warehouse", str(db_path)),
        _table_row("Excel Report", str(excel_path)),
        _table_row("Markdown Digest", str(digest_md_path)),
        _table_row(
            "HTML Digest",
            str(digest_html_path) if digest_html_path is not None else "skipped (--skip-html)",
        ),
        subrule,
        "  DATA QUALITY SCORECARD",
        subrule,
        _table_row("Total Rows Ingested", _fmt_int(_field(scorecard, "total_rows"))),
        _table_row("Clean Rows Accepted", _fmt_int(_field(scorecard, "clean_row_count"))),
        _table_row("Quarantined Rows", _fmt_int(_field(scorecard, "quarantined_row_count"))),
        _table_row("Completeness", _fmt_float(_field(scorecard, "completeness_pct"), suffix="%")),
        _table_row("Validity", _fmt_float(_field(scorecard, "validity_pct"), suffix="%")),
        _table_row("Uniqueness", _fmt_float(_field(scorecard, "uniqueness_pct"), suffix="%")),
        subrule,
        "  OVERALL KPIs (LATEST WEEK)",
        subrule,
        _table_row("Total Shipments", _fmt_int(_field(summary, "total_shipments"))),
        _table_row("Delivered Shipments", _fmt_int(_field(summary, "delivered_count"))),
        _table_row("OTD Rate", otd_display),
        _table_row(
            "First-Attempt Success",
            _fmt_float(_field(summary, "first_attempt_success_pct"), suffix="%"),
        ),
        _table_row(
            "Avg Transit Time",
            _fmt_float(_field(summary, "avg_transit_days"), suffix=" days"),
        ),
        _table_row(
            "P95 Transit Time",
            _fmt_float(_field(summary, "p95_transit_days"), suffix=" days"),
        ),
        _table_row(
            "Avg Injection Lag",
            _fmt_float(_field(summary, "avg_injection_lag_hours"), suffix=" hrs"),
        ),
        _table_row("Lost Claims", _fmt_int(_field(summary, "lost_claim_count"))),
        subrule,
        "  ACTIVE DEVIATIONS",
        subrule,
        _table_row(
            "Active Alerts",
            f"{int(active_alerts)}  (CRITICAL: {int(critical_alerts)}, WARNING: {warning_alerts})",
        ),
        "  Top Alerts:",
        *_format_top_alerts(alerts_df, limit=3),
        rule,
    ]
    return "\n".join(lines)


def main(argv: Sequence[str] | None = None) -> int:
    """CLI entrypoint returning process exit code."""
    parser = build_parser()
    args = parser.parse_args(argv)

    if not args.input.exists() or not args.input.is_file():
        print(f"Error: Input file not found: {args.input}", file=sys.stderr)
        return 1

    try:
        pipeline_out = run_pipeline(
            input_path=args.input,
            db_path=args.db_path,
            excel_out=args.excel_out,
            digest_md_out=args.digest_md_out,
            digest_html_out=args.digest_html_out,
            skip_html=args.skip_html,
        )
    except SchemaError as exc:
        print(f"Schema error: {exc}", file=sys.stderr)
        return 2
    except duckdb.Error as exc:
        print(f"Database error: {exc}", file=sys.stderr)
        return 1
    except (
        FileNotFoundError,
        OSError,
        UnicodeDecodeError,
        csv.Error,
        pd.errors.ParserError,
        pd.errors.EmptyDataError,
    ) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    outputs = pipeline_out["outputs"]
    print(
        format_summary(
            pipeline_out["result"],
            input_path=outputs["input"],
            db_path=outputs["db"],
            excel_path=outputs["excel"],
            digest_md_path=outputs["digest_md"],
            digest_html_path=outputs["digest_html"],
        )
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
