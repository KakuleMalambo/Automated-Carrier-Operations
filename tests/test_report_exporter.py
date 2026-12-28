"""Tests for src.report_exporter (Excel workbook, Markdown digest, HTML digest)."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from src.report_exporter import (
    SHEET_ALERTS,
    SHEET_BREAKDOWN,
    SHEET_EXEC_SUMMARY,
    SHEET_LOGS,
    _to_excel_value,
    export_excel_report,
    export_html_digest,
    export_markdown_digest,
)


@dataclass
class _DummyQualityScorecard:
    total_rows: int
    clean_row_count: int
    quarantined_row_count: int
    completeness_pct: float
    validity_pct: float
    uniqueness_pct: float
    defect_breakdown: dict[str, int]


@pytest.fixture
def sample_summary() -> dict:
    return {
        "latest_week": "2026-12-21",
        "previous_week": "2026-12-14",
        "total_shipments": 2150,
        "delivered_count": 1980,
        "lost_claim_count": 12,
        "delayed_count": 48,
        "in_transit_count": 110,
        "otd_rate_pct": 89.4,
        "otd_delta_pp": -2.15,
        "first_attempt_success_pct": 92.3,
        "avg_transit_days": 3.42,
        "transit_delta_days": 0.35,
        "p95_transit_days": 6.10,
        "avg_injection_lag_hours": 14.25,
        "lag_delta_hours": 1.80,
        "active_alert_count": 4,
        "critical_alert_count": 2,
        "total_shipments_all_weeks": 24000,
    }


@pytest.fixture
def sample_scorecard_dc() -> _DummyQualityScorecard:
    return _DummyQualityScorecard(
        total_rows=24200,
        clean_row_count=24000,
        quarantined_row_count=200,
        completeness_pct=99.15,
        validity_pct=99.40,
        uniqueness_pct=99.85,
        defect_breakdown={
            "missing_required_field": 85,
            "duplicate_tracking_number": 60,
            "invalid_country_code": 35,
            "negative_weight_kg": 20,
        },
    )


@pytest.fixture
def sample_scorecard_dict() -> dict:
    return {
        "total_rows": 1000,
        "clean_row_count": 990,
        "quarantined_row_count": 10,
        "completeness_pct": 99.0,
        "validity_pct": 99.5,
        "uniqueness_pct": 100.0,
        "defect_breakdown": {"bad_timestamp": 10},
    }


@pytest.fixture
def sample_kpi_df() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": "DHL_EU",
            "direction": "outbound",
            "lane": "DE-IT",
            "total_shipments": 420,
            "delivered_count": 395,
            "in_transit_count": 15,
            "delayed_count": 8,
            "lost_claim_count": 2,
            "otd_rate_pct": 79.5,  # Critical (< 82%)
            "first_attempt_success_pct": 88.2,
            "avg_injection_lag_hours": 11.4,
            "avg_transit_days": 4.85,
            "p95_transit_days": 7.2,
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "DPD_INT",
            "direction": "outbound",
            "lane": "DE-FR",
            "total_shipments": 510,
            "delivered_count": 490,
            "in_transit_count": 12,
            "delayed_count": 7,
            "lost_claim_count": 1,
            "otd_rate_pct": 86.0,  # Warning (< 88%)
            "first_attempt_success_pct": 91.5,
            "avg_injection_lag_hours": 13.0,
            "avg_transit_days": 3.12,
            "p95_transit_days": 5.0,
        },
        {
            "week_start": "2026-12-14",
            "carrier_code": "GLS_EURO",
            "direction": "inbound_return",
            "lane": "DE-NL",
            "total_shipments": 300,
            "delivered_count": 295,
            "in_transit_count": 2,
            "delayed_count": 3,
            "lost_claim_count": 0,
            "otd_rate_pct": 95.2,  # Good
            "first_attempt_success_pct": 96.8,
            "avg_injection_lag_hours": 9.1,
            "avg_transit_days": 2.05,
            "p95_transit_days": 3.4,
        },
    ])


@pytest.fixture
def sample_alerts_df() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": "DPD_INT",
            "direction": "outbound",
            "lane": "DE-FR",
            "alert_type": "OTD_DROP",
            "severity": "WARNING",
            "metric_name": "otd_rate_pct",
            "current_value": 86.0,
            "baseline_mean": 92.5,
            "baseline_std": 1.2,
            "threshold_value": 88.0,
            "delta_value": -6.5,
            "owner_category": "Carrier Escalation",
            "recommended_action": "Request lane recovery plan from DPD_INT.",
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "DHL_EU",
            "direction": "outbound",
            "lane": "DE-IT",
            "alert_type": "OTD_CRITICAL",
            "severity": "CRITICAL",
            "metric_name": "otd_rate_pct",
            "current_value": 79.5,
            "baseline_mean": 93.0,
            "baseline_std": 1.4,
            "threshold_value": 82.0,
            "delta_value": -13.5,
            "owner_category": "Carrier Escalation",
            "recommended_action": "Escalate immediately to DHL_EU regional ops director.",
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "CORREOS_EXP",
            "direction": "outbound",
            "lane": "DE-ES",
            "alert_type": "INJECTION_LAG_SPIKE",
            "severity": "CRITICAL",
            "metric_name": "avg_injection_lag_hours",
            "current_value": 27.4,
            "baseline_mean": 11.0,
            "baseline_std": 2.0,
            "threshold_value": 24.0,
            "delta_value": 16.4,
            "owner_category": "Hub Injection Ops",
            "recommended_action": "Audit dock staging queue at HUB_FRA_01.",
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "POSTNORD",
            "direction": "outbound",
            "lane": "DE-SE",
            "alert_type": "TRANSIT_SPIKE",
            "severity": "WARNING",
            "metric_name": "avg_transit_days",
            "current_value": 5.3,
            "baseline_mean": 4.1,
            "baseline_std": 0.3,
            "threshold_value": 4.85,
            "delta_value": 1.2,
            "owner_category": "Carrier Escalation",
            "recommended_action": "Verify Sweden customs clearance batch delays.",
        },
    ])


@pytest.fixture
def sample_claims_df() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "shipment_id": "SHP-1001",
            "tracking_number": "TRK-99001",
            "carrier_code": "DHL_EU",
            "direction": "outbound",
            "lane": "DE-IT",
            "hub_code": "HUB_FRA_01",
            "pallet_injected_at": pd.Timestamp("2026-12-10 08:30:00"),
            "promised_sla_days": 4,
            "weight_kg": 2.45,
        }
    ])


@pytest.fixture
def sample_quarantine_df() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "shipment_id": "SHP-BAD-1",
            "tracking_number": "TRK-BAD-1",
            "carrier_code": "GLS_EURO",
            "direction": "outbound",
            "origin_country": "DE",
            "destination_country": "XX",
            "pallet_injected_at": pd.Timestamp("2026-12-15 10:00:00"),
            "weight_kg": -1.2,
            "failure_reason": "invalid_country_code; negative_weight_kg",
        }
    ])


@pytest.fixture
def sample_hub_lag_df() -> pd.DataFrame:
    return pd.DataFrame([
        {"hub_code": "HUB_BER_01", "shipment_count": 620, "avg_injection_lag_hours": 10.5},
        {"hub_code": "HUB_FRA_01", "shipment_count": 810, "avg_injection_lag_hours": 25.2},
    ])


def test_export_excel_report_structure_and_styling(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dc: _DummyQualityScorecard,
    sample_kpi_df: pd.DataFrame,
    sample_alerts_df: pd.DataFrame,
    sample_claims_df: pd.DataFrame,
    sample_quarantine_df: pd.DataFrame,
    sample_hub_lag_df: pd.DataFrame,
) -> None:
    out_file = tmp_path / "nested" / "carrier_kpi_report.xlsx"
    result = export_excel_report(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dc,
        kpi_df=sample_kpi_df,
        alerts_df=sample_alerts_df,
        claims_df=sample_claims_df,
        quarantine_df=sample_quarantine_df,
        hub_lag_df=sample_hub_lag_df,
    )
    assert result == out_file
    assert out_file.exists()

    wb = load_workbook(out_file)
    assert wb.sheetnames == [
        SHEET_EXEC_SUMMARY,
        SHEET_ALERTS,
        SHEET_BREAKDOWN,
        SHEET_LOGS,
    ]

    # Executive Summary checks
    ws_exec = wb[SHEET_EXEC_SUMMARY]
    assert ws_exec.views.sheetView[0].showGridLines is False
    exec_values = [cell.value for row in ws_exec.iter_rows() for cell in row if cell.value is not None]
    assert any("2026-12-21" in str(v) for v in exec_values)
    assert any("Hub Injection Lag Summary" in str(v) for v in exec_values)
    assert any("missing_required_field" in str(v) for v in exec_values)
    # Hub FRA 01 lag 25.2 >= 24 should be highlighted red
    fra_lag_cells = [
        cell for row in ws_exec.iter_rows() for cell in row if cell.value == 25.2
    ]
    assert len(fra_lag_cells) == 1
    assert fra_lag_cells[0].fill.fgColor.rgb.endswith("FDE2E1")

    # Deviation Alerts checks
    ws_alerts = wb[SHEET_ALERTS]
    assert ws_alerts.freeze_panes == "A2"
    assert ws_alerts.auto_filter.ref == "A1:N5"
    # Sorted CRITICAL first, then WARNING
    sev_col = [ws_alerts.cell(row=r, column=6).value for r in range(2, 6)]
    assert sev_col == ["CRITICAL", "CRITICAL", "WARNING", "WARNING"]
    assert ws_alerts.cell(row=2, column=1).fill.fgColor.rgb.endswith("FDE2E1")
    assert ws_alerts.cell(row=2, column=6).font.color.rgb.endswith("9B1C1C")
    assert ws_alerts.cell(row=4, column=1).fill.fgColor.rgb.endswith("FEF3C7")
    assert ws_alerts.cell(row=4, column=6).font.color.rgb.endswith("92400E")

    # Carrier × Lane Breakdown checks
    ws_bk = wb[SHEET_BREAKDOWN]
    assert ws_bk.freeze_panes == "A2"
    assert ws_bk.auto_filter.ref == "A1:N4"
    # OTD Rate % stored as ratio (e.g. 0.795) with 0.0% format
    otd_cells = [ws_bk.cell(row=r, column=10) for r in range(2, 5)]
    otd_values = {round(c.value, 4): c for c in otd_cells}
    assert 0.795 in otd_values
    assert otd_values[0.795].number_format == "0.0%"
    assert otd_values[0.795].fill.fgColor.rgb.endswith("FDE2E1")
    assert 0.86 in otd_values
    assert otd_values[0.86].fill.fgColor.rgb.endswith("FEF3C7")
    assert 0.952 in otd_values
    # Shipments count format and transit days format
    assert ws_bk.cell(row=2, column=5).number_format == "#,##0"
    assert ws_bk.cell(row=2, column=13).number_format == "0.00"
    assert len(ws_bk.conditional_formatting) >= 1

    # Claims & Quarantine Log checks
    ws_logs = wb[SHEET_LOGS]
    log_values = [cell.value for row in ws_logs.iter_rows() for cell in row if cell.value is not None]
    assert "Section A: Lost Claims Parcels" in log_values
    assert "Section B: Quarantined Data Defects" in log_values
    assert "SHP-1001" in log_values
    assert "SHP-BAD-1" in log_values
    assert "invalid_country_code; negative_weight_kg" in log_values


def test_export_excel_report_empty_edge_cases_and_dict_scorecard(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    out_file = tmp_path / "empty_report.xlsx"
    export_excel_report(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dict,
        kpi_df=pd.DataFrame(),
        alerts_df=pd.DataFrame(),
        claims_df=pd.DataFrame(),
        quarantine_df=pd.DataFrame(),
        hub_lag_df=None,
    )

    wb = load_workbook(out_file)
    assert wb.sheetnames == [
        SHEET_EXEC_SUMMARY,
        SHEET_ALERTS,
        SHEET_BREAKDOWN,
        SHEET_LOGS,
    ]
    ws_alerts = wb[SHEET_ALERTS]
    assert "No active deviations detected" in str(ws_alerts.cell(row=2, column=1).value)
    assert ws_alerts.cell(row=2, column=1).fill.fgColor.rgb.endswith("DCFCE7")

    ws_logs = wb[SHEET_LOGS]
    log_texts = [str(c.value) for r in ws_logs.iter_rows() for c in r if c.value is not None]
    assert any("No lost claim parcels recorded" in t for t in log_texts)
    assert any("No quarantined data defects recorded" in t for t in log_texts)


def test_export_markdown_digest_caps_top_3(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dc: _DummyQualityScorecard,
    sample_alerts_df: pd.DataFrame,
) -> None:
    out_file = tmp_path / "digest" / "weekly_ops_digest.md"
    result = export_markdown_digest(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dc,
        alerts_df=sample_alerts_df,
    )
    assert result == out_file
    content = out_file.read_text(encoding="utf-8")

    assert "2026-12-21" in content
    assert "89.4%" in content
    assert "-2.15 pp" in content
    assert "24,200" in content
    assert "missing_required_field" in content

    # Top 3 should prioritize the two CRITICAL alerts (|delta| 16.4, 13.5) and largest WARNING (|delta| 6.5)
    assert "CORREOS_EXP" in content
    assert "DHL_EU" in content
    assert "DPD_INT" in content
    # 4th alert (POSTNORD, WARNING, delta 1.2) must NOT appear in the Top 3 list
    assert "POSTNORD" not in content
    assert "Showing top 3 of 4 active deviations" in content


def test_export_markdown_digest_empty_alerts(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    out_file = tmp_path / "empty_digest.md"
    export_markdown_digest(out_file, sample_summary, sample_scorecard_dict, pd.DataFrame())
    content = out_file.read_text(encoding="utf-8")
    assert "No active deviations detected" in content


def test_export_html_digest_standalone_and_escaped(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    xss_alerts = pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": "DHL_EU<script>alert(1)</script>",
            "direction": "outbound",
            "lane": "DE-IT",
            "alert_type": "OTD_CRITICAL",
            "severity": "CRITICAL",
            "metric_name": "otd_rate_pct",
            "current_value": 78.0,
            "baseline_mean": 92.0,
            "baseline_std": 1.1,
            "threshold_value": 82.0,
            "delta_value": -14.0,
            "owner_category": "Carrier & Ops",
            "recommended_action": 'Check "hub" <urgent> & escalate.',
        }
    ])
    scorecard_with_html = dict(sample_scorecard_dict)
    scorecard_with_html["defect_breakdown"] = {"<b>bad</b>": 5}

    out_file = tmp_path / "weekly_ops_digest.html"
    result = export_html_digest(
        output_path=out_file,
        summary=sample_summary,
        scorecard=scorecard_with_html,
        alerts_df=xss_alerts,
    )
    assert result == out_file
    content = out_file.read_text(encoding="utf-8")

    assert content.startswith("<!DOCTYPE html>")
    assert "2026-12-21" in content
    assert "89.4%" in content
    assert "http://" not in content and "https://" not in content  # No external CDN
    assert "<script>" not in content
    assert "&lt;script&gt;alert(1)&lt;/script&gt;" in content
    assert "Carrier &amp; Ops" in content
    assert "&lt;urgent&gt; &amp; escalate." in content
    assert "&lt;b&gt;bad&lt;/b&gt;" in content
    assert "CRITICAL" in content


def test_export_html_digest_polish_humanized_labels_units_grid_and_responsive(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dc: _DummyQualityScorecard,
) -> None:
    alerts = pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": f"CAR_{i}",
            "direction": "inbound_return" if i == 0 else "outbound",
            "lane": "DE-IT",
            "alert_type": "OTD_CRITICAL",
            "severity": "CRITICAL" if i < 6 else "WARNING",
            "metric_name": metric,
            "current_value": cur,
            "baseline_mean": base,
            "baseline_std": 1.0,
            "threshold_value": base,
            "delta_value": cur - base,
            "owner_category": "Carrier Ops",
            "recommended_action": "Review lane.",
        }
        for i, (metric, cur, base) in enumerate([
            ("otd_rate_pct", 0.0, 79.35),
            ("avg_injection_lag_hours", 28.39, 10.87),
            ("avg_transit_days", 5.32, 3.15),
            ("p95_transit_days", 8.10, 5.20),
            ("otd_rate_pct", 89.0, 90.0),
            ("otd_rate_pct", 88.5, 90.0),
            ("otd_rate_pct", 84.0, 90.0),
            ("avg_transit_days", 4.6, 3.5),
            ("otd_rate_pct", 85.0, 90.0),
        ])
    ])

    out_file = tmp_path / "polished_digest.html"
    export_html_digest(out_file, sample_summary, sample_scorecard_dc, alerts)
    content = out_file.read_text(encoding="utf-8")

    # Humanized labels & explicit units on top 3 alerts (sorted by severity then |delta|)
    assert "OTD Rate" in content
    assert "<strong>0.00%</strong> vs 79.35%" in content
    assert "(-79.35 pp)" in content or "&Delta; -79.35 pp" in content
    assert "Avg Injection Lag" in content
    assert "<strong>28.39 h</strong> vs 10.87 h" in content
    assert "&Delta; +17.52 h" in content
    assert "P95 Transit Days" in content
    assert "<strong>8.10 d</strong> vs 5.20 d" in content
    assert "&Delta; +2.90 d" in content
    assert "Inbound Return" in content
    assert "Outbound" in content

    # Remaining alert breakdown summary (9 total, top 3 are all CRITICAL -> 3 critical, 3 warning remaining)
    assert "Showing top 3 of 9 active deviations (3 critical, 3 warning remaining). See the Excel workbook for the complete register." in content

    # Humanized defect labels with crisp spacing in 2-column grid
    assert 'Missing required field: <strong style="color:#23211D;">85</strong>' in content
    assert 'Duplicate tracking number: <strong style="color:#23211D;">60</strong>' in content
    assert "missing_required_field" not in content
    assert " : " not in content
    assert 'class="defect-cell"' in content
    assert "<ul " not in content

    # Gentler outer sand frame, terracotta top accent stripe, responsive media query, zero CDN
    assert "background:#EDE6D6;" in content
    assert "height:4px;background:#9B411C;" in content
    assert "@media (max-width: 600px)" in content
    assert 'class="kpi-cell"' in content
    assert "http://" not in content and "https://" not in content
    assert "margin:6px -5px 0;" not in content
    assert "margin:6px 0 0;" in content


def test_to_excel_value_neutralizes_formula_injection(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    payloads = ["=1+1", "+1+1", "-1+1", "@SUM(1,2)", "\t=1+1", "\r=EVIL()"]
    for payload in payloads:
        assert _to_excel_value(payload) == f"'{payload}"

    # Actual numeric values must never be converted to strings
    assert _to_excel_value(-5) == -5
    assert isinstance(_to_excel_value(-5), int)
    assert _to_excel_value(-12.34) == -12.34
    assert isinstance(_to_excel_value(-12.34), float)
    assert _to_excel_value(42) == 42
    assert _to_excel_value("safe_text") == "safe_text"

    # End-to-end check inside exported workbook
    evil_alerts = pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": payload,
            "direction": "outbound",
            "lane": "DE-IT",
            "alert_type": "SLA Breach",
            "severity": "CRITICAL",
            "metric_name": "otd_rate_pct",
            "current_value": 50.0,
            "baseline_mean": 90.0,
            "baseline_std": 1.0,
            "threshold_value": 82.0,
            "delta_value": -40.0,
            "owner_category": "Carrier Ops",
            "recommended_action": payload,
        }
        for payload in payloads
    ])
    out_file = tmp_path / "formula_safe.xlsx"
    export_excel_report(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dict,
        kpi_df=pd.DataFrame(),
        alerts_df=evil_alerts,
        claims_df=pd.DataFrame(),
        quarantine_df=pd.DataFrame(),
    )
    wb = load_workbook(out_file)
    ws_alerts = wb[SHEET_ALERTS]
    carriers = [ws_alerts.cell(row=r, column=2).value for r in range(2, 2 + len(payloads))]
    # XML 1.0 normalizes bare CR (\r) to LF (\n) during xlsx round-trip; leading quote is preserved.
    assert set(carriers) == {f"'{p.replace(chr(13), chr(10))}" for p in payloads}
    assert all(ws_alerts.cell(row=r, column=2).data_type == "s" for r in range(2, 2 + len(payloads)))


def test_hub_lag_delta_column_not_flagged_by_absolute_thresholds(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    hub_df = pd.DataFrame([
        {
            "hub_code": "HUB_BER_02",
            "shipment_count": 500,
            "avg_injection_lag_hours": 25.2,
            "lag_delta_hours": 25.0,
        },
        {
            "hub_code": "HUB_MUC_01",
            "shipment_count": 400,
            "avg_injection_lag_hours": 10.0,
            "lag_delta_hours": 19.5,
        },
    ])
    out_file = tmp_path / "hub_delta.xlsx"
    export_excel_report(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dict,
        kpi_df=pd.DataFrame(),
        alerts_df=pd.DataFrame(),
        claims_df=pd.DataFrame(),
        quarantine_df=pd.DataFrame(),
        hub_lag_df=hub_df,
    )
    wb = load_workbook(out_file)
    ws_exec = wb[SHEET_EXEC_SUMMARY]

    # Absolute lag >= 24h is still flagged red
    abs_lag_cells = [c for row in ws_exec.iter_rows() for c in row if c.value == 25.2]
    assert len(abs_lag_cells) == 1
    assert abs_lag_cells[0].fill.fgColor.rgb.endswith("FDE2E1")

    # Delta columns >= 18h / >= 24h must NOT receive warning/critical fills
    delta_25_cells = [c for row in ws_exec.iter_rows() for c in row if c.value == 25.0]
    assert len(delta_25_cells) == 1
    assert not delta_25_cells[0].fill.fgColor.rgb.endswith("FDE2E1")
    assert not delta_25_cells[0].fill.fgColor.rgb.endswith("FEF3C7")

    delta_19_cells = [c for row in ws_exec.iter_rows() for c in row if c.value == 19.5]
    assert len(delta_19_cells) == 1
    assert not delta_19_cells[0].fill.fgColor.rgb.endswith("FEF3C7")
    assert not delta_19_cells[0].fill.fgColor.rgb.endswith("FDE2E1")


def test_alerts_sheet_dynamic_row_height_and_exec_footer_merge(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    long_action = (
        "Escalate immediately to regional hub operations, audit weekend staging queue "
        "timestamps, verify carrier handover SLAs, and schedule daily recovery review."
    )
    assert len(long_action) >= 150

    alerts = pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": "DHL_EU",
            "direction": "outbound",
            "lane": "DE-IT",
            "alert_type": "SLA Breach",
            "severity": "CRITICAL",
            "metric_name": "otd_rate_pct",
            "current_value": 75.0,
            "baseline_mean": 92.0,
            "baseline_std": 1.0,
            "threshold_value": 82.0,
            "delta_value": -17.0,
            "owner_category": "Carrier Escalation",
            "recommended_action": long_action,
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "DPD_INT",
            "direction": "outbound",
            "lane": "DE-FR",
            "alert_type": "SLA Breach",
            "severity": "WARNING",
            "metric_name": "otd_rate_pct",
            "current_value": 86.0,
            "baseline_mean": 92.0,
            "baseline_std": 1.0,
            "threshold_value": 88.0,
            "delta_value": -6.0,
            "owner_category": "Carrier Escalation",
            "recommended_action": "Monitor lane.",
        },
    ])
    out_file = tmp_path / "dynamic_height.xlsx"
    export_excel_report(
        output_path=out_file,
        summary=sample_summary,
        scorecard=sample_scorecard_dict,
        kpi_df=pd.DataFrame(),
        alerts_df=alerts,
        claims_df=pd.DataFrame(),
        quarantine_df=pd.DataFrame(),
    )
    wb = load_workbook(out_file)

    ws_alerts = wb[SHEET_ALERTS]
    assert ws_alerts.row_dimensions[2].height > 30
    assert ws_alerts.row_dimensions[2].height >= 66
    assert ws_alerts.row_dimensions[3].height == 24

    ws_exec = wb[SHEET_EXEC_SUMMARY]
    footer_row = next(
        c.row
        for row in ws_exec.iter_rows()
        for c in row
        if c.value and "Generated automatically" in str(c.value)
    )
    merged_ranges = {str(r) for r in ws_exec.merged_cells.ranges}
    assert f"A{footer_row}:G{footer_row}" in merged_ranges


def test_export_markdown_digest_humanized_labels_and_units(
    tmp_path: Path,
    sample_summary: dict,
    sample_scorecard_dict: dict,
) -> None:
    alerts = pd.DataFrame([
        {
            "week_start": "2026-12-21",
            "carrier_code": "DHL_EU",
            "direction": "inbound_return",
            "lane": "DE->CH",
            "alert_type": "SLA Breach",
            "severity": "CRITICAL",
            "metric_name": "otd_rate_pct",
            "current_value": 0.0,
            "baseline_mean": 79.38,
            "baseline_std": 2.0,
            "threshold_value": 82.0,
            "delta_value": -79.38,
            "owner_category": "Carrier Escalation",
            "recommended_action": "Escalate immediately.",
        },
        {
            "week_start": "2026-12-21",
            "carrier_code": "SWISS_POST",
            "direction": "inbound_return",
            "lane": "DE->CH",
            "alert_type": "Injection Lag",
            "severity": "CRITICAL",
            "metric_name": "avg_injection_lag_hours",
            "current_value": 28.39,
            "baseline_mean": 10.87,
            "baseline_std": 1.2,
            "threshold_value": 24.0,
            "delta_value": 17.52,
            "owner_category": "Integration/Tracking Check",
            "recommended_action": "Inspect handover timestamps.",
        },
    ])
    out_file = tmp_path / "humanized_digest.md"
    export_markdown_digest(out_file, sample_summary, sample_scorecard_dict, alerts)
    content = out_file.read_text(encoding="utf-8")

    assert "OTD Rate" in content
    assert "**0.00%** vs 79.38% (Δ -79.38 pp)" in content
    assert "Avg Injection Lag" in content
    assert "**28.39 h** vs 10.87 h (Δ +17.52 h)" in content
    assert "Inbound Return" in content
    assert "otd_rate_pct" not in content
    assert "avg_injection_lag_hours" not in content
    assert "inbound_return" not in content
