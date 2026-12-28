"""Streamlit Ops Explorer for Carrier Operations KPI & Deviation Monitor.

Warm editorial bento design inspired by natural parchment, pine green, and terracotta accents.

Launch with:
    streamlit run src/dashboard.py
"""

from __future__ import annotations

import base64
import calendar
import html
import json
import subprocess
import sys
import textwrap
from collections import Counter
from datetime import date
from pathlib import Path
from typing import Any

import altair as alt
import duckdb
import numpy as np
import pandas as pd
import streamlit as st

from src.config import (
    DEFAULT_DB_PATH,
    DEFAULT_EXCEL_REPORT,
    DEFAULT_SAMPLE_CSV,
    DIRECTIONS,
    INJECTION_LAG_CRITICAL_HOURS,
    INJECTION_LAG_THRESHOLD_HOURS,
    OTD_CRITICAL_THRESHOLD_PCT,
    OTD_WARNING_THRESHOLD_PCT,
    PROJECT_ROOT,
    TABLE_CLEAN_SHIPMENTS,
    TABLE_DEVIATION_ALERTS,
    TABLE_DQ_SCORECARD,
    TABLE_KPI_SNAPSHOTS,
    TABLE_QUARANTINE_RECORDS,
)

# ---------------------------------------------------------------------------
# Brand Palette & Constants
# ---------------------------------------------------------------------------
EXPECTED_TABLES: tuple[str, ...] = (
    TABLE_CLEAN_SHIPMENTS,
    TABLE_QUARANTINE_RECORDS,
    TABLE_KPI_SNAPSHOTS,
    TABLE_DEVIATION_ALERTS,
    TABLE_DQ_SCORECARD,
)

COLOR_CANVAS = "#FAF7F0"
COLOR_SAND = "#F1ECE0"
COLOR_ELEVATED = "#FFFDF8"
COLOR_BORDER = "#DFD7C4"
COLOR_INK = "#23211D"
COLOR_MUTED = "#6E685C"

COLOR_PINE = "#2F4529"
COLOR_PINE_LIGHT = "#6F8666"
COLOR_SAGE = "#9DB094"
COLOR_TERRACOTTA = "#9B411C"
COLOR_TERRACOTTA_SOFT = "#D8A88A"
COLOR_AMBER = "#B05719"
COLOR_GOLD = "#C88A2E"
COLOR_SUCCESS = "#3E6B38"
COLOR_WARNING = "#B05719"
COLOR_CRITICAL = "#9B411C"
COLOR_SAGE_DOT = "#86C174"

METRIC_LABELS: dict[str, str] = {
    "otd_rate_pct": "OTD %",
    "avg_injection_lag_hours": "Injection Lag (h)",
    "avg_transit_days": "Transit Time (d)",
    "p95_transit_days": "P95 Transit (d)",
    "first_attempt_success_pct": "1st Attempt %",
    "lost_claim_count": "Lost Claims",
}

DIRECTION_LABELS: dict[str, str] = {
    "outbound": "Outbound",
    "inbound_return": "Inbound return",
}

HERO_BANNER_PATH = PROJECT_ROOT / "assets" / "hero_banner.jpg"

DAY_TYPE_WEEKDAY = "Weekday (Mon–Fri)"
DAY_TYPE_WEEKEND = "Weekend (Sat–Sun)"

TIMESTAMP_COLS: tuple[str, ...] = (
    "pallet_injected_at",
    "carrier_handed_over_at",
    "first_attempt_at",
    "delivered_at",
)

NAV_OVERVIEW = "Overview"
NAV_DEVIATIONS = "Deviations"
NAV_ANALYTICS = "Analytics & Trends"
NAV_QUALITY = "Data Quality"


# ---------------------------------------------------------------------------
# Custom CSS & Theme
# ---------------------------------------------------------------------------
PAGE_CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:ital,opsz,wght@0,9..40,400;0,9..40,500;0,9..40,600;0,9..40,700;1,9..40,400&family=Playfair+Display:ital,wght@0,400;0,500;0,600;1,400;1,500&display=swap');

:root {
    --canvas: #FAF7F0;
    --sand: #F1ECE0;
    --elevated: #FFFDF8;
    --border: #DFD7C4;
    --ink: #23211D;
    --muted: #6E685C;
    --pine: #2F4529;
    --pine-mid: #4B6642;
    --sage: #9DB094;
    --terracotta: #9B411C;
    --amber: #B05719;
    --amber-accent: #D87A3A;
}

/* Canvas & Typography */
html, body, .stApp {
    overflow-x: hidden;
}

.stApp {
    background-color: var(--canvas);
    color: var(--ink);
    font-family: 'DM Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif;
}

header[data-testid="stHeader"] {
    background-color: transparent;
    height: 1.8rem;
}

.block-container {
    padding-top: 1.4rem;
    padding-bottom: 2.0rem;
    max-width: 1380px;
}

/* Kill Streamlit's negative bottom margin on markdown blocks so vertical == horizontal gaps */
[data-testid="stMainBlockContainer"] [data-testid="stElementContainer"],
[data-testid="stMainBlockContainer"] [data-testid="stMarkdown"],
[data-testid="stMainBlockContainer"] [data-testid="stMarkdownContainer"] {
    margin-top: 0 !important;
    margin-bottom: 0 !important;
    padding-bottom: 0 !important;
}
[data-testid="stMainBlockContainer"] [data-testid="stMarkdownContainer"] > p:last-child {
    margin-bottom: 0 !important;
}

/* Exact symmetrical 0.65rem (~10.4px) bento tile gutters */
[data-testid="stMainBlockContainer"] [data-testid="stHorizontalBlock"] {
    gap: 0.65rem !important;
}
[data-testid="stMainBlockContainer"] [data-testid="stVerticalBlock"] {
    gap: 0.65rem !important;
}

/* Pure CSS Grid bento rows: guaranteed equal heights & zero overlap */
.bento-grid-top {
    display: grid;
    grid-template-columns: 1.12fr 1.24fr 0.98fr;
    gap: 0.65rem;
    align-items: stretch;
    margin: 0;
}
.bento-grid-bottom {
    display: grid;
    grid-template-columns: 1.08fr 1.16fr 0.96fr;
    gap: 0.65rem;
    align-items: stretch;
    margin: 0;
}
.bento-grid-top > *,
.bento-grid-bottom > * {
    min-width: 0;
}

/* Sidebar parchment rail */
section[data-testid="stSidebar"] {
    background-color: var(--sand);
    border-right: 1px solid var(--border);
}

section[data-testid="stSidebar"] .stRadio > div {
    gap: 0.25rem;
}

section[data-testid="stSidebar"] .stRadio label {
    background: transparent;
    border-radius: 12px;
    padding: 0.42rem 0.72rem;
    margin: 0;
    border: 1px solid transparent;
    transition: all 0.15s ease;
    cursor: pointer;
}

section[data-testid="stSidebar"] .stRadio label:has(input:checked) {
    background: var(--elevated);
    border: 1px solid var(--border);
    box-shadow: 0 1px 4px rgba(35, 33, 29, 0.05);
}

section[data-testid="stSidebar"] .stRadio label p {
    font-size: 0.90rem;
    font-weight: 500;
    color: var(--ink);
}

/* Brand lockup */
.brand-lockup {
    display: flex;
    align-items: center;
    gap: 0.65rem;
    padding: 0.2rem 0.1rem 0.75rem;
}
.brand-wordmark {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.45rem;
    font-weight: 500;
    color: var(--ink);
    letter-spacing: -0.02em;
    line-height: 1;
}
.brand-wordmark em {
    font-style: italic;
    color: var(--pine);
}
.sidebar-section-label {
    font-size: 0.68rem;
    font-weight: 600;
    letter-spacing: 0.11em;
    text-transform: uppercase;
    color: var(--muted);
    margin: 0.72rem 0 0.28rem;
}
.sidebar-alert-banner {
    display: flex;
    align-items: center;
    justify-content: space-between;
    background: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 14px;
    padding: 0.52rem 0.78rem;
    margin-bottom: 0.65rem;
}
.sidebar-alert-dot {
    display: inline-flex;
    align-items: center;
    justify-content: center;
    min-width: 24px;
    height: 24px;
    padding: 0 7px;
    border-radius: 999px;
    background: var(--amber);
    color: #FFFDF8;
    font-size: 0.74rem;
    font-weight: 700;
}
.sidebar-alert-ok {
    background: var(--pine);
}

/* Sidebar expander polish */
section[data-testid="stSidebar"] details {
    background: rgba(255, 253, 248, 0.55);
    border: 1px solid var(--border);
    border-radius: 12px;
}
section[data-testid="stSidebar"] summary p {
    font-size: 0.76rem;
    font-weight: 600;
    letter-spacing: 0.04em;
    color: var(--muted);
}

/* Top micro bar */
.top-micro-bar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 0.45rem;
    margin: 0;
}
.micro-crumbs {
    font-size: 0.70rem;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: var(--muted);
    font-weight: 500;
}
.micro-pills {
    display: flex;
    align-items: center;
    flex-wrap: wrap;
    gap: 0.4rem;
}
.micro-pill {
    display: inline-flex;
    align-items: center;
    gap: 0.35rem;
    padding: 0.26rem 0.68rem;
    border-radius: 999px;
    font-size: 0.68rem;
    font-weight: 600;
    letter-spacing: 0.04em;
    border: 1px solid var(--border);
    background: var(--sand);
    color: var(--ink);
    white-space: nowrap;
}
.micro-pill-dark {
    background: var(--pine);
    border-color: var(--pine);
    color: #FAF6EE;
}
.micro-pill-alert {
    background: #F6E0D5;
    border-color: #E2B5A2;
    color: var(--terracotta);
}

/* Hero Banner */
.hero-banner {
    position: relative;
    border-radius: 22px;
    border: 1px solid var(--border);
    background-color: var(--sand);
    background-size: cover;
    background-position: right center;
    background-repeat: no-repeat;
    padding: 1.6rem 1.9rem 1.4rem;
    margin: 0;
    overflow: hidden;
    box-shadow: 0 2px 10px rgba(35, 33, 29, 0.04);
}
.hero-banner::before {
    content: "";
    position: absolute;
    inset: 0;
    pointer-events: none;
    z-index: 1;
    background: transparent;
}
.hero-inner {
    max-width: 64%;
    position: relative;
    z-index: 2;
}
.hero-eyebrow {
    font-size: 0.68rem;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    color: #565045;
    font-weight: 600;
    margin-bottom: 0.5rem;
}
.hero-title {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 2.3rem;
    font-weight: 400;
    color: var(--ink);
    line-height: 1.12;
    letter-spacing: -0.02em;
    margin: 0 0 0.6rem;
}
.hero-title em {
    font-style: italic;
    color: var(--pine);
}
.hero-copy {
    font-size: 0.86rem;
    line-height: 1.5;
    color: #3E3930;
    font-weight: 400;
    max-width: 560px;
    margin-bottom: 0.95rem;
}
.hero-chips {
    display: flex;
    flex-wrap: wrap;
    gap: 0.45rem;
}
.hero-chip {
    display: inline-block;
    padding: 0.28rem 0.76rem;
    border-radius: 999px;
    border: 1px dashed #B5AA94;
    background: rgba(255, 253, 248, 0.84);
    color: #353129;
    font-size: 0.72rem;
    font-weight: 500;
}
.hero-chip strong {
    color: var(--pine);
    font-weight: 700;
}

/* Bento Cards */
.bento-card {
    border-radius: 20px;
    padding: 1.18rem 1.25rem 1.08rem;
    height: 100%;
    box-sizing: border-box;
    border: 1px solid var(--border);
    box-shadow: 0 2px 8px rgba(35, 33, 29, 0.035);
    display: flex;
    flex-direction: column;
    justify-content: space-between;
}
.bento-terracotta {
    background: linear-gradient(155deg, #A3451E 0%, #8C3815 100%);
    border-color: #7F3212;
    color: #FAF6EE;
    min-height: 318px;
}
.bento-pine {
    background: linear-gradient(155deg, #324A2C 0%, #263921 100%);
    border-color: #21321C;
    color: #F5F2EA;
    min-height: 318px;
}
.bento-sand {
    background: var(--sand);
    border-color: var(--border);
    color: var(--ink);
    min-height: 318px;
}
.bento-light {
    background: var(--sand);
    border-color: var(--border);
    color: var(--ink);
    min-height: 332px;
}
.bento-header {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 0.45rem;
    margin-bottom: 0.45rem;
}
.bento-title-serif {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.24rem;
    font-weight: 400;
    letter-spacing: -0.01em;
    line-height: 1.15;
    white-space: nowrap;
}
.bento-eyebrow {
    font-size: 0.62rem;
    letter-spacing: 0.09em;
    text-transform: uppercase;
    opacity: 0.88;
    font-weight: 600;
    white-space: nowrap;
}
.bento-pill-dark {
    display: inline-block;
    padding: 0.22rem 0.66rem;
    border-radius: 999px;
    background: var(--pine);
    color: #FAF6EE;
    font-size: 0.66rem;
    font-weight: 700;
    letter-spacing: 0.07em;
    text-transform: uppercase;
    white-space: nowrap;
}
.bento-pill-rust {
    display: inline-block;
    padding: 0.22rem 0.66rem;
    border-radius: 999px;
    background: var(--terracotta);
    color: #FAF6EE;
    font-size: 0.66rem;
    font-weight: 700;
    letter-spacing: 0.07em;
    text-transform: uppercase;
    white-space: nowrap;
}
.hero-stat-row {
    display: flex;
    align-items: baseline;
    gap: 0.55rem;
    flex-wrap: wrap;
    margin: 0.22rem 0 0.22rem;
}
.hero-stat-lg {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 2.3rem;
    font-weight: 400;
    line-height: 1.05;
    letter-spacing: -0.02em;
}
.hero-stat-unit {
    font-size: 0.68rem;
    letter-spacing: 0.09em;
    text-transform: uppercase;
    opacity: 0.88;
    font-weight: 600;
}
.mini-metrics-row {
    display: flex;
    gap: 1.2rem;
    margin-top: 0.5rem;
    flex-wrap: wrap;
}
.mini-metric-val {
    font-size: 0.94rem;
    font-weight: 700;
    line-height: 1.2;
}
.mini-metric-lbl {
    font-size: 0.66rem;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    opacity: 0.88;
    margin-top: 0.1rem;
}
.bento-footer-note {
    font-size: 0.70rem;
    opacity: 0.92;
    border-top: 1px solid rgba(250, 246, 238, 0.2);
    padding-top: 0.52rem;
    margin-top: 0.55rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 0.35rem 0.6rem;
}

/* Quick-nav buttons beneath Row 3 bento cards */
[data-testid="stMainBlockContainer"] [data-testid="stColumn"] button[kind="secondary"],
[data-testid="stMainBlockContainer"] [data-testid="stColumn"] button[data-testid="stBaseButton-secondary"] {
    background-color: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 12px;
    color: var(--pine);
    font-size: 0.76rem;
    font-weight: 600;
    letter-spacing: 0.01em;
    padding: 0.42rem 0.85rem;
    transition: all 0.15s ease;
}
[data-testid="stMainBlockContainer"] [data-testid="stColumn"] button[kind="secondary"]:hover,
[data-testid="stMainBlockContainer"] [data-testid="stColumn"] button[data-testid="stBaseButton-secondary"]:hover {
    background-color: var(--pine);
    border-color: var(--pine);
    color: #FAF6EE;
}

/* Calendar Card */
.cal-weekdays {
    display: grid;
    grid-template-columns: repeat(7, 1fr);
    gap: 4px;
    text-align: center;
    font-size: 0.66rem;
    font-weight: 600;
    letter-spacing: 0.08em;
    color: var(--muted);
    margin-bottom: 5px;
}
.cal-grid {
    display: grid;
    grid-template-columns: repeat(7, 1fr);
    gap: 4px;
}
.cal-day {
    height: 30px;
    border-radius: 999px;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    font-size: 0.72rem;
    font-weight: 600;
    color: #3D3830;
    background: rgba(255, 253, 248, 0.65);
    border: 1px solid transparent;
    line-height: 1;
    cursor: default;
}
.cal-day-empty {
    background: transparent;
}
.cal-day-week {
    background: #E9DEC9;
    border-color: #D9C8AA;
}
.cal-day-active {
    background: var(--amber);
    color: #FFFDF8;
    font-weight: 700;
    box-shadow: 0 2px 6px rgba(176, 87, 25, 0.35);
}
.cal-dots {
    display: flex;
    gap: 2px;
    margin-top: 2px;
}
.cal-dot {
    width: 4px;
    height: 4px;
    border-radius: 999px;
}
.cal-month-bar {
    display: flex;
    align-items: center;
    justify-content: center;
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.04rem;
    color: var(--ink);
    margin: 0.55rem 0 0.25rem;
}
.cal-legend {
    display: flex;
    align-items: center;
    justify-content: center;
    flex-wrap: nowrap;
    gap: 0.48rem;
    font-size: 0.60rem;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    color: var(--muted);
    margin-bottom: 0.42rem;
    white-space: nowrap;
}
.cal-summary-pill {
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: nowrap;
    gap: 0.35rem;
    background: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 0.40rem 0.65rem;
    font-size: 0.69rem;
    color: var(--ink);
    white-space: nowrap;
}

/* Lower Bento Lists */
.counter-strip {
    display: flex;
    justify-content: space-between;
    gap: 0.55rem;
    padding-bottom: 0.62rem;
    margin-bottom: 0.6rem;
    border-bottom: 1px solid var(--border);
    flex-wrap: nowrap;
}
.counter-num {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.26rem;
    font-weight: 500;
    color: var(--ink);
    line-height: 1.05;
    white-space: nowrap;
}
.counter-lbl {
    font-size: 0.60rem;
    letter-spacing: 0.05em;
    text-transform: uppercase;
    color: var(--muted);
    display: flex;
    align-items: center;
    gap: 0.24rem;
    margin-top: 0.14rem;
    white-space: nowrap;
}
.tiny-dot {
    display: inline-block;
    width: 6px;
    height: 6px;
    border-radius: 999px;
}
.feed-item {
    display: flex;
    align-items: flex-start;
    gap: 0.58rem;
    padding: 0.48rem 0;
    border-bottom: 1px solid rgba(223, 215, 196, 0.75);
}
.feed-item:last-child {
    border-bottom: none;
}
.sev-dot {
    width: 8px;
    height: 8px;
    min-width: 8px;
    border-radius: 999px;
    margin-top: 5px;
    background: #8E8574;
}
.sev-dot-crit {
    background: var(--terracotta);
}
.sev-dot-warn {
    background: var(--amber);
}
.feed-main {
    flex: 1;
    min-width: 0;
}
.feed-title {
    font-size: 0.80rem;
    font-weight: 600;
    color: var(--ink);
    line-height: 1.25;
}
.feed-sub {
    font-size: 0.70rem;
    color: #5C564B;
    margin-top: 0.18rem;
    line-height: 1.35;
}
.tag-crit {
    display: inline-block;
    padding: 0.12rem 0.48rem;
    border-radius: 999px;
    background: #F6DDD2;
    color: #843312;
    font-size: 0.66rem;
    font-weight: 700;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    margin-right: 0.35rem;
    white-space: nowrap;
}
.tag-warn {
    display: inline-block;
    padding: 0.12rem 0.48rem;
    border-radius: 999px;
    background: #FBEAD1;
    color: #804109;
    font-size: 0.66rem;
    font-weight: 700;
    letter-spacing: 0.04em;
    text-transform: uppercase;
    margin-right: 0.35rem;
    white-space: nowrap;
}
.tag-pine {
    display: inline-block;
    padding: 0.12rem 0.5rem;
    border-radius: 999px;
    background: #E1EADF;
    color: var(--pine);
    font-size: 0.66rem;
    font-weight: 700;
    letter-spacing: 0.04em;
    white-space: nowrap;
}
.defect-chip-wrap {
    display: flex;
    flex-wrap: wrap;
    gap: 0.38rem;
    margin-top: 0.45rem;
}
.defect-chip {
    display: inline-flex;
    align-items: center;
    gap: 0.32rem;
    padding: 0.25rem 0.62rem;
    border-radius: 999px;
    background: var(--elevated);
    border: 1px solid var(--border);
    font-size: 0.70rem;
    color: var(--ink);
}
.defect-chip strong {
    color: var(--terracotta);
}
.dq-highlight-bar {
    background: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 12px;
    padding: 0.55rem 0.78rem;
    margin-top: 0.7rem;
    display: flex;
    align-items: center;
    justify-content: space-between;
    flex-wrap: wrap;
    gap: 0.35rem;
    font-size: 0.73rem;
}
.dq-scope-note {
    font-size: 0.68rem;
    color: var(--muted);
    margin-top: 0.38rem;
}

/* Pure CSS Grid for Data Quality KPI Scorecard (never truncates values) */
.dq-kpi-grid {
    display: grid;
    grid-template-columns: repeat(6, minmax(0, 1fr));
    gap: 0.65rem;
    margin: 0;
}
.dq-kpi-card {
    background-color: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 0.95rem 1.0rem;
    box-shadow: 0 1px 4px rgba(35, 33, 29, 0.03);
    min-width: 0;
}
.dq-kpi-label {
    font-size: 0.66rem;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: var(--muted);
    font-weight: 600;
    margin-bottom: 0.35rem;
    white-space: nowrap;
}
.dq-kpi-value {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.55rem;
    font-weight: 500;
    color: var(--ink);
    line-height: 1.1;
    white-space: nowrap;
}
.dq-kpi-card-pine .dq-kpi-value { color: var(--pine); }
.dq-kpi-card-rust .dq-kpi-value { color: var(--terracotta); }

@media (max-width: 1180px) {
    .dq-kpi-grid {
        grid-template-columns: repeat(3, minmax(0, 1fr));
    }
}
@media (max-width: 640px) {
    .dq-kpi-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
    }
}

/* Native Streamlit polish */
div[data-testid="stMetric"] {
    background-color: var(--elevated);
    border: 1px solid var(--border);
    border-radius: 16px;
    padding: 0.85rem 1rem;
    box-shadow: 0 1px 4px rgba(35, 33, 29, 0.03);
}
div[data-testid="stMetricLabel"] p {
    font-size: 0.68rem !important;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    color: var(--muted) !important;
    font-weight: 600;
}
div[data-testid="stMetricValue"] {
    font-family: 'Playfair Display', Georgia, serif !important;
    font-size: 1.65rem !important;
    color: var(--ink) !important;
}
.page-heading {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.95rem;
    font-weight: 400;
    color: var(--ink);
    margin: 0.1rem 0 0.2rem;
}
.page-heading em {
    font-style: italic;
    color: var(--pine);
}
.page-sub {
    color: var(--muted);
    font-size: 0.84rem;
    margin-bottom: 1rem;
}
.section-card-title {
    font-family: 'Playfair Display', Georgia, serif;
    font-size: 1.25rem;
    font-weight: 400;
    color: var(--ink);
    margin: 0.15rem 0 0.15rem;
}
.severity-pill {
    display: inline-block;
    padding: 0.16rem 0.6rem;
    border-radius: 999px;
    font-size: 0.72rem;
    font-weight: 700;
    letter-spacing: 0.04em;
}
.severity-critical {
    background-color: #F6DDD2;
    color: #9B411C;
    border: 1px solid #E2B5A2;
}
.severity-warning {
    background-color: #FBEAD1;
    color: #9A5513;
    border: 1px solid #E8C794;
}
.severity-ok {
    background-color: #E1EADF;
    color: #2F4529;
    border: 1px solid #BACBB4;
}

/* Responsive Breakpoints (Laptop -> Tablet -> Mobile) */
@media (max-width: 1180px) {
    .hero-inner {
        max-width: 78%;
    }
    .hero-banner::before {
        background: linear-gradient(
            90deg,
            rgba(241, 236, 224, 0.96) 0%,
            rgba(241, 236, 224, 0.90) 58%,
            rgba(241, 236, 224, 0.45) 78%,
            rgba(241, 236, 224, 0.0) 95%
        );
    }
    .hero-title {
        font-size: 1.95rem;
    }
    .hero-stat-lg {
        font-size: 2.0rem;
    }
    .bento-card {
        padding: 1.15rem 1.2rem 1.05rem;
    }
    .block-container {
        padding-left: 1.5rem;
        padding-right: 1.5rem;
    }
}

@media (max-width: 1120px) {
    .bento-grid-top,
    .bento-grid-bottom {
        grid-template-columns: 1fr 1fr;
    }
    .bento-grid-top > :last-child,
    .bento-grid-bottom > :last-child {
        grid-column: 1 / -1;
    }
}

@media (max-width: 900px) {
    .bento-grid-top,
    .bento-grid-bottom {
        grid-template-columns: 1fr;
    }
    .bento-grid-top > :last-child,
    .bento-grid-bottom > :last-child {
        grid-column: auto;
    }
    [data-testid="stMainBlockContainer"] [data-testid="stHorizontalBlock"] {
        flex-wrap: wrap !important;
    }
    [data-testid="stMainBlockContainer"] [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
        flex: 1 1 100% !important;
        min-width: 100% !important;
        max-width: 100% !important;
    }
    .hero-inner {
        max-width: 100%;
    }
    .hero-banner::before {
        background: linear-gradient(
            180deg,
            rgba(241, 236, 224, 0.94) 0%,
            rgba(241, 236, 224, 0.90) 65%,
            rgba(241, 236, 224, 0.84) 100%
        );
    }
    .bento-card,
    .bento-terracotta,
    .bento-pine,
    .bento-sand,
    .bento-light {
        min-height: auto;
        height: auto;
    }
    .block-container {
        padding-top: 2.1rem;
        padding-left: 1.0rem;
        padding-right: 1.0rem;
        padding-bottom: 1.8rem;
    }
}

@media (max-width: 640px) {
    .hero-title {
        font-size: 1.6rem;
    }
    .hero-banner {
        padding: 1.15rem 1.2rem;
    }
    .hero-copy {
        font-size: 0.82rem;
    }
    .top-micro-bar {
        flex-direction: column;
        align-items: flex-start;
        gap: 0.35rem;
    }
    .cal-day {
        height: 26px;
        font-size: 0.68rem;
    }
    .bento-title-serif {
        font-size: 1.18rem;
    }
    .hero-stat-lg {
        font-size: 1.85rem;
    }
    .block-container {
        padding-left: 0.75rem;
        padding-right: 0.75rem;
    }
    .page-heading {
        font-size: 1.55rem;
    }
}
</style>
"""


def _html(content: str) -> str:
    """Strip common indentation and blank lines so Markdown never treats HTML as code."""
    lines = [line.strip() for line in textwrap.dedent(content).splitlines() if line.strip()]
    return "\n".join(lines)


@st.cache_data(show_spinner=False)
def _load_hero_banner_data_uri() -> str:
    """Return a base64 data URI for the panoramic hero banner if available."""
    if not HERO_BANNER_PATH.exists():
        return ""
    encoded = base64.b64encode(HERO_BANNER_PATH.read_bytes()).decode("ascii")
    return f"data:image/jpeg;base64,{encoded}"


def _brand_logo_svg() -> str:
    return (
        '<svg width="34" height="34" viewBox="0 0 36 36" fill="none" xmlns="http://www.w3.org/2000/svg">'
        '<circle cx="18" cy="18" r="17" fill="#2F4529"/>'
        '<path d="M18 8L26.5 12.8V23.2L18 28L9.5 23.2V12.8L18 8Z" '
        'stroke="#FAF6EE" stroke-width="1.8" stroke-linejoin="round"/>'
        '<path d="M9.5 12.8L18 17.6L26.5 12.8M18 17.6V28" '
        'stroke="#FAF6EE" stroke-width="1.6" stroke-linejoin="round"/>'
        '<circle cx="24.5" cy="11.5" r="3" fill="#D87A3A"/>'
        "</svg>"
    )


# ---------------------------------------------------------------------------
# Data Loading & Normalization
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Loading DuckDB warehouse…")
def load_warehouse_data(db_path_str: str, db_mtime_ns: int) -> dict[str, pd.DataFrame]:
    """Read all pipeline tables from DuckDB in read-only mode and close cleanly."""
    _ = db_mtime_ns  # Included in cache key so pipeline re-runs refresh data.
    conn = duckdb.connect(db_path_str, read_only=True)
    try:
        existing_tables = {row[0] for row in conn.execute("SHOW TABLES").fetchall()}
        tables: dict[str, pd.DataFrame] = {}
        for table_name in EXPECTED_TABLES:
            if table_name in existing_tables:
                tables[table_name] = conn.execute(f'SELECT * FROM "{table_name}"').df()
            else:
                tables[table_name] = pd.DataFrame()
        return tables
    finally:
        conn.close()


def _coerce_week_start(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty or "week_start" not in df.columns:
        return df
    out = df.copy()
    out["week_start"] = pd.to_datetime(out["week_start"], errors="coerce").dt.normalize()
    return out


def _coerce_timestamps(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    for col in TIMESTAMP_COLS:
        if col in out.columns:
            out[col] = pd.to_datetime(out[col], errors="coerce")
    return out


def prepare_tables(raw_tables: dict[str, pd.DataFrame]) -> dict[str, pd.DataFrame]:
    """Normalize dates, timestamps, and string casing across loaded tables."""
    clean_df = _coerce_timestamps(_coerce_week_start(raw_tables.get(TABLE_CLEAN_SHIPMENTS, pd.DataFrame())))
    if not clean_df.empty and {"pallet_injected_at", "carrier_handed_over_at"}.issubset(clean_df.columns):
        lag_hours = (
            clean_df["carrier_handed_over_at"] - clean_df["pallet_injected_at"]
        ).dt.total_seconds() / 3600.0
        clean_df["injection_lag_hours"] = lag_hours.where(lag_hours >= 0)
        dow = clean_df["pallet_injected_at"].dt.day_of_week
        clean_df["day_type"] = np.where(dow >= 5, DAY_TYPE_WEEKEND, DAY_TYPE_WEEKDAY)
        clean_df.loc[dow.isna(), "day_type"] = pd.NA

    if not clean_df.empty and {"pallet_injected_at", "delivered_at"}.issubset(clean_df.columns):
        transit_days = (
            clean_df["delivered_at"] - clean_df["pallet_injected_at"]
        ).dt.total_seconds() / 86400.0
        clean_df["transit_days"] = transit_days.where(transit_days >= 0)

    kpi_df = _coerce_week_start(raw_tables.get(TABLE_KPI_SNAPSHOTS, pd.DataFrame()))
    alerts_df = _coerce_week_start(raw_tables.get(TABLE_DEVIATION_ALERTS, pd.DataFrame()))
    if not alerts_df.empty and "severity" in alerts_df.columns:
        alerts_df["severity_norm"] = alerts_df["severity"].astype(str).str.upper().str.strip()

    quarantine_df = _coerce_timestamps(raw_tables.get(TABLE_QUARANTINE_RECORDS, pd.DataFrame()))
    scorecard_df = raw_tables.get(TABLE_DQ_SCORECARD, pd.DataFrame()).copy()

    return {
        TABLE_CLEAN_SHIPMENTS: clean_df,
        TABLE_KPI_SNAPSHOTS: kpi_df,
        TABLE_DEVIATION_ALERTS: alerts_df,
        TABLE_QUARANTINE_RECORDS: quarantine_df,
        TABLE_DQ_SCORECARD: scorecard_df,
    }


def apply_common_filters(
    df: pd.DataFrame,
    direction: str,
    carriers: list[str],
    lanes: list[str],
    week_range: tuple[date, date] | None,
) -> pd.DataFrame:
    """Apply sidebar operational filters safely if matching columns exist."""
    if df.empty:
        return df

    mask = pd.Series(True, index=df.index)
    if direction != "All" and "direction" in df.columns:
        mask &= df["direction"].astype(str) == direction
    if carriers and "carrier_code" in df.columns:
        mask &= df["carrier_code"].astype(str).isin(carriers)
    if lanes and "lane" in df.columns:
        mask &= df["lane"].astype(str).isin(lanes)
    if week_range is not None and "week_start" in df.columns:
        start_ts = pd.Timestamp(week_range[0]).normalize()
        end_ts = pd.Timestamp(week_range[1]).normalize()
        mask &= df["week_start"].between(start_ts, end_ts)
    return df.loc[mask].copy()


# ---------------------------------------------------------------------------
# Analytics Helpers
# ---------------------------------------------------------------------------
def _weighted_avg(values: pd.Series, weights: pd.Series) -> float:
    valid = values.notna() & weights.notna() & (weights > 0)
    if valid.any():
        return float(np.average(values.loc[valid], weights=weights.loc[valid]))
    non_null = values.dropna()
    return float(non_null.mean()) if not non_null.empty else float("nan")


def compute_weekly_kpis(kpi_df: pd.DataFrame, clean_df: pd.DataFrame) -> pd.DataFrame:
    """Roll up KPI snapshots by week using proper shipment/delivery weighting."""
    if kpi_df.empty or "week_start" not in kpi_df.columns:
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []
    for week, group in kpi_df.groupby("week_start", sort=True):
        total = float(group["total_shipments"].sum()) if "total_shipments" in group else 0.0
        delivered = float(group["delivered_count"].sum()) if "delivered_count" in group else 0.0
        in_transit = float(group["in_transit_count"].sum()) if "in_transit_count" in group else 0.0
        delayed = float(group["delayed_count"].sum()) if "delayed_count" in group else 0.0
        lost = float(group["lost_claim_count"].sum()) if "lost_claim_count" in group else 0.0

        ship_weights = group["total_shipments"] if "total_shipments" in group else pd.Series(1.0, index=group.index)
        deliv_weights = group["delivered_count"] if "delivered_count" in group else ship_weights

        otd = _weighted_avg(group["otd_rate_pct"], deliv_weights) if "otd_rate_pct" in group else float("nan")
        first_att = (
            _weighted_avg(group["first_attempt_success_pct"], deliv_weights)
            if "first_attempt_success_pct" in group
            else float("nan")
        )
        avg_lag = (
            _weighted_avg(group["avg_injection_lag_hours"], ship_weights)
            if "avg_injection_lag_hours" in group
            else float("nan")
        )
        avg_transit = (
            _weighted_avg(group["avg_transit_days"], deliv_weights)
            if "avg_transit_days" in group
            else float("nan")
        )
        p95_transit = (
            _weighted_avg(group["p95_transit_days"], deliv_weights)
            if "p95_transit_days" in group
            else float("nan")
        )

        rows.append(
            {
                "week_start": week,
                "total_shipments": int(round(total)),
                "delivered_count": int(round(delivered)),
                "in_transit_count": int(round(in_transit)),
                "delayed_count": int(round(delayed)),
                "lost_claim_count": int(round(lost)),
                "otd_rate_pct": otd,
                "first_attempt_success_pct": first_att,
                "avg_injection_lag_hours": avg_lag,
                "avg_transit_days": avg_transit,
                "p95_transit_days": p95_transit,
            }
        )

    weekly_df = pd.DataFrame(rows).sort_values("week_start").reset_index(drop=True)

    # Prefer exact filtered P95 transit days from clean_shipments when available.
    if not clean_df.empty and {"week_start", "transit_days"}.issubset(clean_df.columns):
        delivered_mask = clean_df["transit_days"].notna()
        if "parcel_status" in clean_df.columns:
            delivered_mask &= clean_df["parcel_status"].astype(str).isin(["delivered", "delayed"])
        exact_p95 = (
            clean_df.loc[delivered_mask]
            .groupby("week_start", sort=True)["transit_days"]
            .quantile(0.95)
            .rename("exact_p95_transit_days")
        )
        if not exact_p95.empty:
            weekly_df = weekly_df.merge(exact_p95, on="week_start", how="left")
            weekly_df["p95_transit_days"] = weekly_df["exact_p95_transit_days"].combine_first(
                weekly_df["p95_transit_days"]
            )
            weekly_df = weekly_df.drop(columns=["exact_p95_transit_days"])

    return weekly_df


def aggregate_carrier_lane_week(latest_kpi_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate KPI rows to one row per (carrier_code, lane) for heatmap & summary."""
    if latest_kpi_df.empty or not {"carrier_code", "lane"}.issubset(latest_kpi_df.columns):
        return pd.DataFrame()

    rows: list[dict[str, Any]] = []
    for (carrier, lane), group in latest_kpi_df.groupby(["carrier_code", "lane"], sort=True):
        ship_w = group["total_shipments"] if "total_shipments" in group else pd.Series(1.0, index=group.index)
        deliv_w = group["delivered_count"] if "delivered_count" in group else ship_w
        rows.append(
            {
                "carrier_code": carrier,
                "lane": lane,
                "total_shipments": int(group["total_shipments"].sum()) if "total_shipments" in group else 0,
                "delivered_count": int(group["delivered_count"].sum()) if "delivered_count" in group else 0,
                "lost_claim_count": int(group["lost_claim_count"].sum()) if "lost_claim_count" in group else 0,
                "otd_rate_pct": _weighted_avg(group["otd_rate_pct"], deliv_w) if "otd_rate_pct" in group else float("nan"),
                "first_attempt_success_pct": (
                    _weighted_avg(group["first_attempt_success_pct"], deliv_w)
                    if "first_attempt_success_pct" in group
                    else float("nan")
                ),
                "avg_injection_lag_hours": (
                    _weighted_avg(group["avg_injection_lag_hours"], ship_w)
                    if "avg_injection_lag_hours" in group
                    else float("nan")
                ),
                "avg_transit_days": (
                    _weighted_avg(group["avg_transit_days"], deliv_w)
                    if "avg_transit_days" in group
                    else float("nan")
                ),
                "p95_transit_days": (
                    _weighted_avg(group["p95_transit_days"], deliv_w)
                    if "p95_transit_days" in group
                    else float("nan")
                ),
            }
        )
    return pd.DataFrame(rows)


def compute_hub_daytype_lag(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Summarize weekday vs weekend injection lag hours by hub."""
    required = {"hub_code", "day_type", "injection_lag_hours"}
    if clean_df.empty or not required.issubset(clean_df.columns):
        return pd.DataFrame()

    valid = clean_df.dropna(subset=["hub_code", "day_type", "injection_lag_hours"])
    if valid.empty:
        return pd.DataFrame()

    return (
        valid.groupby(["hub_code", "day_type"], as_index=False)
        .agg(
            shipments=("injection_lag_hours", "count"),
            avg_lag_hours=("injection_lag_hours", "mean"),
            median_lag_hours=("injection_lag_hours", "median"),
            p95_lag_hours=("injection_lag_hours", lambda s: float(np.quantile(s, 0.95))),
        )
        .sort_values(["hub_code", "day_type"])
        .reset_index(drop=True)
    )


def split_failure_reasons(reason_value: Any) -> list[str]:
    """Parse a semicolon-separated failure_reason string into clean defect tokens."""
    if reason_value is None or (isinstance(reason_value, float) and np.isnan(reason_value)):
        return []
    tokens = [part.strip() for part in str(reason_value).split(";")]
    return [tok for tok in tokens if tok]


def parse_defect_breakdown(
    quarantine_df: pd.DataFrame,
    scorecard_df: pd.DataFrame,
) -> pd.DataFrame:
    """Count individual defect types from quarantine_records (with JSON fallback)."""
    counter: Counter[str] = Counter()
    total_quarantined = len(quarantine_df)

    if not quarantine_df.empty and "failure_reason" in quarantine_df.columns:
        for val in quarantine_df["failure_reason"]:
            for defect in split_failure_reasons(val):
                counter[defect] += 1

    if not counter and not scorecard_df.empty and "defect_breakdown_json" in scorecard_df.columns:
        raw_json = scorecard_df.iloc[0]["defect_breakdown_json"]
        if isinstance(raw_json, str) and raw_json.strip():
            try:
                parsed = json.loads(raw_json)
                if isinstance(parsed, dict):
                    for k, v in parsed.items():
                        counter[str(k)] += int(v)
            except (json.JSONDecodeError, TypeError, ValueError):
                pass
        elif isinstance(raw_json, dict):
            for k, v in raw_json.items():
                counter[str(k)] += int(v)

        if total_quarantined == 0 and "quarantined_row_count" in scorecard_df.columns:
            total_quarantined = int(scorecard_df.iloc[0]["quarantined_row_count"] or 0)

    if not counter:
        return pd.DataFrame(columns=["defect_type", "count", "pct_of_quarantined"])

    denom = max(total_quarantined, 1)
    rows = [
        {
            "defect_type": defect,
            "count": count,
            "pct_of_quarantined": round((count / denom) * 100.0, 1),
        }
        for defect, count in counter.most_common()
    ]
    return pd.DataFrame(rows)


def df_to_csv_bytes(df: pd.DataFrame) -> bytes:
    """Serialize a DataFrame to UTF-8 CSV bytes for download buttons."""
    return df.to_csv(index=False).encode("utf-8")


def _fmt_num(val: float | int | None, fmt: str, suffix: str = "") -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "—"
    return f"{val:{fmt}}{suffix}"


def _esc(val: Any) -> str:
    return html.escape(str(val), quote=True)


def _format_direction(val: Any) -> str:
    raw = str(val or "").strip()
    if not raw or raw == "All":
        return "Combined directions"
    return DIRECTION_LABELS.get(raw.lower(), raw.replace("_", " ").capitalize())


def _format_metric_label(metric_name: Any) -> str:
    raw = str(metric_name or "").strip()
    return METRIC_LABELS.get(raw, raw.replace("_", " ").title() if raw else "—")


def _format_metric_value(val: Any, metric_name: Any) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "—"
    m = str(metric_name or "").strip()
    if m in ("otd_rate_pct", "first_attempt_success_pct"):
        return f"{float(val):.1f}%"
    if m == "avg_injection_lag_hours":
        return f"{float(val):.1f}h"
    if m in ("avg_transit_days", "p95_transit_days"):
        return f"{float(val):.2f}d"
    return f"{float(val):.2f}"


def _set_nav_page(page: str) -> None:
    """Callback to switch active sidebar navigation page cleanly."""
    st.session_state["sidebar_nav_page"] = page


def _select_latest_week_alerts(
    alerts_df: pd.DataFrame,
    latest_week_ts: pd.Timestamp | None,
) -> tuple[pd.DataFrame, bool]:
    """Return latest-week alerts (or fallback to full filtered alerts if none exist for that week).

    Returns (scoped_df, is_latest_week_scope).
    """
    sorted_alerts = _sort_alerts_df(alerts_df)
    if sorted_alerts.empty or latest_week_ts is None or "week_start" not in sorted_alerts.columns:
        return sorted_alerts, False
    latest_alerts = sorted_alerts.loc[sorted_alerts["week_start"] == latest_week_ts]
    if not latest_alerts.empty:
        return latest_alerts, True
    return sorted_alerts, False


# ---------------------------------------------------------------------------
# Inline SVG Micro-Charts for Bento Hero Cards
# ---------------------------------------------------------------------------
def _build_bar_svg(weekly_df: pd.DataFrame) -> str:
    """Vertical cream/apricot bar chart of weekly delayed parcels for the terracotta card."""
    if weekly_df.empty or "delayed_count" not in weekly_df.columns:
        return ""

    data = weekly_df.tail(10).reset_index(drop=True)
    n = len(data)
    values = [float(v) if pd.notna(v) else 0.0 for v in data["delayed_count"]]
    labels = [pd.Timestamp(w).strftime("%b %d") for w in data["week_start"]]
    max_val = max(values) if values and max(values) > 0 else 1.0
    peak_idx = int(np.argmax(values)) if values else -1
    last_idx = n - 1

    w, h = 296, 108
    top_pad = 16
    bar_area_h = 68
    base_y = top_pad + bar_area_h
    slot = w / max(n, 1)
    bw = min(17.0, slot * 0.56)

    # Pick up to 4 well-spaced x-axis date labels (always including latest bar).
    if n <= 3:
        label_indices = set(range(n))
    else:
        label_indices = {0, n // 3, (2 * n) // 3, n - 1}
        # Ensure minimum index spacing of 2 when n >= 6 to prevent crowding
        ordered = sorted(label_indices)
        filtered_indices: list[int] = [ordered[-1]]
        for idx in reversed(ordered[:-1]):
            if filtered_indices[-1] - idx >= 2:
                filtered_indices.append(idx)
        label_indices = set(filtered_indices)

    parts = [
        f'<svg viewBox="0 0 {w} {h}" width="100%" height="108" xmlns="http://www.w3.org/2000/svg">',
        f'<line x1="0" y1="{base_y}" x2="{w}" y2="{base_y}" stroke="rgba(250,246,238,0.28)" stroke-width="1"/>',
    ]
    for i, val in enumerate(values):
        bh = max(4.0, (val / max_val) * (bar_area_h - 4))
        x = i * slot + (slot - bw) / 2
        y = base_y - bh
        fill = "#FAF6EE" if i == last_idx else "rgba(250,246,238,0.46)"
        if i == last_idx - 1:
            fill = "rgba(250,246,238,0.74)"
        tip = _esc(f"Week {labels[i]}: {int(round(val)):,} delayed")
        parts.append(
            f'<rect x="{x:.1f}" y="{y:.1f}" width="{bw:.1f}" height="{bh:.1f}" rx="3" fill="{fill}">'
            f"<title>{tip}</title></rect>"
        )
        # Value label on peak and latest bars (avoid duplicate if same bar)
        if i == peak_idx or i == last_idx:
            val_anchor = "end" if i == last_idx and i * slot > w * 0.85 else "middle"
            val_x = (x + bw) if val_anchor == "end" else (x + bw / 2)
            parts.append(
                f'<text x="{val_x:.1f}" y="{max(10.0, y - 4):.1f}" text-anchor="{val_anchor}" '
                f'font-size="9" font-weight="600" fill="#FAF6EE" font-family="DM Sans, sans-serif">'
                f"{int(round(val)):,}</text>"
            )
        if i in label_indices:
            anchor = "start" if i == 0 else ("end" if i == last_idx else "middle")
            tx = x if i == 0 else ((x + bw) if i == last_idx else (x + bw / 2))
            parts.append(
                f'<text x="{tx:.1f}" y="{h - 6}" text-anchor="{anchor}" '
                f'font-size="9" fill="rgba(250,246,238,0.88)" font-family="DM Sans, sans-serif">'
                f"{_esc(labels[i])}</text>"
            )
    parts.append("</svg>")
    return "".join(parts)


def _build_sparkline_svg(weekly_df: pd.DataFrame) -> str:
    """Smooth ivory sparkline curve of weekly OTD % with status-colored terminal dot."""
    plot_df = weekly_df.dropna(subset=["otd_rate_pct"]).tail(12).reset_index(drop=True)
    if plot_df.empty:
        return ""

    vals = [float(v) for v in plot_df["otd_rate_pct"]]
    labels = [pd.Timestamp(w).strftime("%b %d") for w in plot_df["week_start"]]
    vmin = min(min(vals), OTD_WARNING_THRESHOLD_PCT - 2.0)
    vmax = max(max(vals), 100.0)
    span = max(vmax - vmin, 1.0)
    floor_lbl = f"{int(np.floor(vmin))}%"

    w, h = 344, 108
    pad_l, pad_r, pad_t, pad_b = 34, 10, 14, 14
    usable_w = w - pad_l - pad_r
    usable_h = h - pad_t - pad_b

    def _xy(idx: int, v: float) -> tuple[float, float]:
        x = pad_l + (idx / max(len(vals) - 1, 1)) * usable_w
        y = pad_t + (1.0 - (v - vmin) / span) * usable_h
        return x, y

    pts = [_xy(i, v) for i, v in enumerate(vals)]
    warn_y = pad_t + (1.0 - (OTD_WARNING_THRESHOLD_PCT - vmin) / span) * usable_h

    path_d = f"M {pts[0][0]:.1f},{pts[0][1]:.1f}"
    for i in range(1, len(pts)):
        x0, y0 = pts[i - 1]
        x1, y1 = pts[i]
        cx = (x0 + x1) / 2
        path_d += f" C {cx:.1f},{y0:.1f} {cx:.1f},{y1:.1f} {x1:.1f},{y1:.1f}"

    area_d = f"{path_d} L {pts[-1][0]:.1f},{h - pad_b + 2:.1f} L {pts[0][0]:.1f},{h - pad_b + 2:.1f} Z"
    lx, ly = pts[-1]
    latest_otd = vals[-1]
    if latest_otd >= OTD_WARNING_THRESHOLD_PCT:
        dot_color = COLOR_SAGE_DOT
        dot_halo = "rgba(134,193,116,0.32)"
    elif latest_otd >= OTD_CRITICAL_THRESHOLD_PCT:
        dot_color = "#D87A3A"
        dot_halo = "rgba(216,122,58,0.32)"
    else:
        dot_color = COLOR_TERRACOTTA
        dot_halo = "rgba(155,65,28,0.38)"

    point_hits = "".join(
        f'<circle cx="{px:.1f}" cy="{py:.1f}" r="5.5" fill="transparent">'
        f'<title>{_esc(f"Week {labels[i]}: {vals[i]:.2f}% OTD")}</title></circle>'
        for i, (px, py) in enumerate(pts)
    )

    # Position the SLA label pill cleanly above or below the dashed line away from nearby curve points.
    pill_w, pill_h = 46.0, 13.0
    pill_x = pad_l + 3.0
    above_y = warn_y - pill_h - 3.0
    below_y = warn_y + 3.0
    nearby_ys = [
        py for px, py in pts if (pill_x - 8.0) <= px <= (pill_x + pill_w + 12.0)
    ]

    def _sla_clearance(cand_y: float) -> float:
        if cand_y < 2.0 or cand_y + pill_h > h - 2.0:
            return -1.0
        if not nearby_ys:
            return 100.0
        center_y = cand_y + pill_h / 2.0
        return min(abs(py - center_y) for py in nearby_ys)

    above_clear = _sla_clearance(above_y)
    below_clear = _sla_clearance(below_y)
    if above_clear >= below_clear and above_clear >= 0.0:
        pill_y = above_y
    elif below_clear >= 0.0:
        pill_y = below_y
    else:
        pill_y = min(max(above_y, 2.0), h - pill_h - 2.0)
    sla_text = f"SLA {OTD_WARNING_THRESHOLD_PCT:.0f}%"

    return (
        f'<svg viewBox="0 0 {w} {h}" width="100%" height="108" xmlns="http://www.w3.org/2000/svg">'
        f'<defs><linearGradient id="pineFill" x1="0" y1="0" x2="0" y2="1">'
        f'<stop offset="0%" stop-color="#FAF6EE" stop-opacity="0.16"/>'
        f'<stop offset="100%" stop-color="#FAF6EE" stop-opacity="0.0"/>'
        f'</linearGradient></defs>'
        f'<text x="{pad_l - 6}" y="{pad_t + 3}" text-anchor="end" font-size="9" '
        f'fill="rgba(245,242,234,0.78)" font-family="DM Sans, sans-serif">100%</text>'
        f'<text x="{pad_l - 6}" y="{h - pad_b + 3}" text-anchor="end" font-size="9" '
        f'fill="rgba(245,242,234,0.78)" font-family="DM Sans, sans-serif">{floor_lbl}</text>'
        f'<line x1="{pad_l}" y1="{warn_y:.1f}" x2="{w - pad_r}" y2="{warn_y:.1f}" '
        f'stroke="rgba(232,184,140,0.5)" stroke-width="1" stroke-dasharray="4 4"/>'
        f'<path d="{area_d}" fill="url(#pineFill)"/>'
        f'<path d="{path_d}" fill="none" stroke="#F5F2EA" stroke-width="2.2" stroke-linecap="round"/>'
        f'<rect x="{pill_x:.1f}" y="{pill_y:.1f}" width="{pill_w:.1f}" height="{pill_h:.1f}" '
        f'rx="3" fill="#263921" fill-opacity="0.88" stroke="rgba(242,202,162,0.28)" stroke-width="0.6"/>'
        f'<text x="{pill_x + pill_w / 2:.1f}" y="{pill_y + 9.5:.1f}" text-anchor="middle" '
        f'font-size="9" font-weight="600" fill="#F2CAA2" font-family="DM Sans, sans-serif">'
        f"{sla_text}</text>"
        f"{point_hits}"
        f'<circle cx="{lx:.1f}" cy="{ly:.1f}" r="6" fill="{dot_halo}"/>'
        f'<circle cx="{lx:.1f}" cy="{ly:.1f}" r="3.4" fill="{dot_color}" stroke="#FAF6EE" stroke-width="1.3">'
        f'<title>{_esc(f"Week {labels[-1]}: {latest_otd:.2f}% OTD")}</title></circle>'
        f"</svg>"
    )


def _build_calendar_card_html(
    latest_week_ts: pd.Timestamp,
    alerts_df: pd.DataFrame,
    clean_df: pd.DataFrame,
    latest_shipments: int,
    active_alerts: int,
    is_latest_week_scope: bool,
) -> str:
    """Render a parchment month calendar highlighting the reporting week & meaningful anomaly days."""
    year = latest_week_ts.year
    month = latest_week_ts.month
    month_label = latest_week_ts.strftime("%B %Y")

    active_week_start = latest_week_ts.date()
    active_week_days = {active_week_start + pd.Timedelta(days=i) for i in range(7)}

    delayed_stats: dict[date, tuple[int, int, float]] = {}
    weekend_lag_days: set[date] = set()
    if not clean_df.empty and "pallet_injected_at" in clean_df.columns:
        month_rows = clean_df.loc[
            (clean_df["pallet_injected_at"].dt.year == year)
            & (clean_df["pallet_injected_at"].dt.month == month)
        ].copy()
        if not month_rows.empty:
            month_rows["_inj_date"] = month_rows["pallet_injected_at"].dt.date
            if "parcel_status" in month_rows.columns:
                month_rows["_is_delayed"] = month_rows["parcel_status"].astype(str) == "delayed"
                daily = month_rows.groupby("_inj_date", sort=True).agg(
                    total=("_is_delayed", "count"),
                    delayed=("_is_delayed", "sum"),
                )
                for d_key, rec in daily.iterrows():
                    tot = int(rec["total"])
                    dly = int(rec["delayed"])
                    pct = (dly / tot * 100.0) if tot > 0 else 0.0
                    delayed_stats[d_key] = (dly, tot, pct)
            if "injection_lag_hours" in month_rows.columns:
                weekend_lag_days = set(
                    month_rows.loc[
                        (month_rows["injection_lag_hours"] >= INJECTION_LAG_THRESHOLD_HOURS)
                        & (month_rows["pallet_injected_at"].dt.day_of_week >= 5),
                        "_inj_date",
                    ]
                    .dropna()
                    .tolist()
                )

    alert_counts_by_week: dict[date, int] = {}
    if not alerts_df.empty and "week_start" in alerts_df.columns:
        for d_val, cnt in pd.to_datetime(alerts_df["week_start"]).dropna().dt.date.value_counts().items():
            alert_counts_by_week[d_val] = int(cnt)

    cal = calendar.Calendar(firstweekday=0)
    cells: list[str] = []
    for day_date in cal.itermonthdates(year, month):
        if day_date.month != month:
            cells.append('<div class="cal-day cal-day-empty"></div>')
            continue

        classes = ["cal-day"]
        if day_date == active_week_start:
            classes.append("cal-day-active")
        elif day_date in active_week_days:
            classes.append("cal-day-week")

        dots: list[str] = []
        notes: list[str] = []
        if day_date == active_week_start:
            notes.append("Week start")
        if day_date in alert_counts_by_week:
            dots.append('<span class="cal-dot" style="background:#9B411C;"></span>')
            n_al = alert_counts_by_week[day_date]
            notes.append(f"{n_al} alert{'s' if n_al != 1 else ''}")

        dly, tot, pct = delayed_stats.get(day_date, (0, 0, 0.0))
        if dly >= 2 and pct >= 5.0:
            dots.append('<span class="cal-dot" style="background:#4B6642;"></span>')
            notes.append(f"{dly} delayed ({pct:.1f}%)")
        elif dly > 0:
            notes.append(f"{dly}/{tot} delayed")

        if day_date in weekend_lag_days:
            dots.append('<span class="cal-dot" style="background:#B05719;"></span>')
            notes.append("Weekend lag spike")

        tooltip = f"{day_date.isoformat()}: {' · '.join(notes)}" if notes else day_date.isoformat()
        dots_html = f'<div class="cal-dots">{"".join(dots[:3])}</div>' if dots else ""

        cells.append(
            f'<div class="{" ".join(classes)}" title="{_esc(tooltip)}">'
            f"<span>{day_date.day}</span>{dots_html}</div>"
        )

    weekdays = "".join(f"<div>{d}</div>" for d in ("M", "T", "W", "T", "F", "S", "S"))
    alert_label = f"{active_alerts} this wk" if is_latest_week_scope else f"{active_alerts} alerts"
    return _html(
        f"""
        <div class="bento-card bento-sand">
          <div>
            <div class="cal-weekdays">{weekdays}</div>
            <div class="cal-grid">{"".join(cells)}</div>
          </div>
          <div>
            <div class="cal-month-bar">
              <span>{_esc(month_label)}</span>
            </div>
            <div class="cal-legend">
              <span><span class="tiny-dot" style="background:#9B411C;"></span> Alerts</span>
              <span title="Days with at least 5% delayed parcels (min 2)"><span class="tiny-dot" style="background:#4B6642;"></span> Delayed</span>
              <span><span class="tiny-dot" style="background:#B05719;"></span> Wknd Lag</span>
            </div>
            <div class="cal-summary-pill">
              <span><strong>Wk {_esc(latest_week_ts.strftime("%b %d"))}</strong> &middot; {latest_shipments:,}</span>
              <span style="color:#9B411C;font-weight:700;">{_esc(alert_label)}</span>
            </div>
          </div>
        </div>
        """
    )


# ---------------------------------------------------------------------------
# Altair Chart Builders (Re-themed to Editorial Palette)
# ---------------------------------------------------------------------------
def _apply_chart_theme(chart: alt.Chart | alt.LayerChart) -> alt.Chart | alt.LayerChart:
    return (
        chart.configure_view(stroke=None, fill=COLOR_ELEVATED)
        .configure(background="transparent", font="DM Sans, sans-serif")
        .configure_axis(
            domainColor=COLOR_BORDER,
            gridColor="#EAE3D2",
            tickColor=COLOR_BORDER,
            labelColor=COLOR_MUTED,
            titleColor=COLOR_INK,
            titleFontWeight=600,
        )
        .configure_legend(labelColor=COLOR_INK, titleColor=COLOR_MUTED)
    )


def build_otd_trend_chart(weekly_df: pd.DataFrame) -> alt.LayerChart:
    """Weekly OTD % trend line with Warning (88%) and Critical (82%) thresholds."""
    plot_df = weekly_df.dropna(subset=["otd_rate_pct"]).copy()
    plot_df["week_label"] = plot_df["week_start"].dt.strftime("%Y-%m-%d")

    min_val = float(plot_df["otd_rate_pct"].min()) if not plot_df.empty else 75.0
    y_min = max(0.0, min(OTD_CRITICAL_THRESHOLD_PCT - 6.0, np.floor(min_val / 5.0) * 5.0 - 2.0))
    y_domain = [y_min, 100.0]

    base = alt.Chart(plot_df).encode(
        x=alt.X("week_start:T", title="Week Starting", axis=alt.Axis(format="%b %d")),
        y=alt.Y("otd_rate_pct:Q", title="On-Time Delivery (%)", scale=alt.Scale(domain=y_domain)),
    )

    line = base.mark_line(color=COLOR_PINE, strokeWidth=2.6, interpolate="monotone")
    points = base.mark_point(color=COLOR_AMBER, filled=True, size=80, stroke=COLOR_ELEVATED, strokeWidth=1.5).encode(
        tooltip=[
            alt.Tooltip("week_label:N", title="Week"),
            alt.Tooltip("otd_rate_pct:Q", title="OTD %", format=".1f"),
            alt.Tooltip("delivered_count:Q", title="Delivered", format=","),
            alt.Tooltip("total_shipments:Q", title="Total Shipments", format=","),
            alt.Tooltip("lost_claim_count:Q", title="Lost Claims", format=","),
        ]
    )

    thresholds = pd.DataFrame(
        [
            {"label": f"Warning ({OTD_WARNING_THRESHOLD_PCT:.0f}%)", "value": OTD_WARNING_THRESHOLD_PCT, "color": COLOR_WARNING},
            {"label": f"Critical ({OTD_CRITICAL_THRESHOLD_PCT:.0f}%)", "value": OTD_CRITICAL_THRESHOLD_PCT, "color": COLOR_CRITICAL},
        ]
    )

    warn_rule = (
        alt.Chart(thresholds.iloc[[0]])
        .mark_rule(color=COLOR_WARNING, strokeDash=[6, 4], strokeWidth=1.6)
        .encode(y="value:Q", tooltip=[alt.Tooltip("label:N", title="Threshold")])
    )
    crit_rule = (
        alt.Chart(thresholds.iloc[[1]])
        .mark_rule(color=COLOR_CRITICAL, strokeDash=[6, 4], strokeWidth=1.6)
        .encode(y="value:Q", tooltip=[alt.Tooltip("label:N", title="Threshold")])
    )
    labels = (
        alt.Chart(thresholds)
        .mark_text(align="left", dx=6, dy=-7, fontSize=11, fontWeight="bold")
        .encode(x=alt.value(0), y="value:Q", text="label:N", color=alt.Color("color:N", scale=None))
    )

    return _apply_chart_theme((line + points + warn_rule + crit_rule + labels).properties(height=320).interactive())


def build_transit_trend_chart(weekly_df: pd.DataFrame) -> alt.Chart:
    """Weekly P95 and Average transit days trend chart."""
    melted = weekly_df.melt(
        id_vars=["week_start", "delivered_count"],
        value_vars=["avg_transit_days", "p95_transit_days"],
        var_name="metric",
        value_name="days",
    ).dropna(subset=["days"])

    label_map = {"avg_transit_days": "Avg Transit Days", "p95_transit_days": "P95 Transit Days"}
    melted["metric_label"] = melted["metric"].map(label_map)
    melted["week_label"] = melted["week_start"].dt.strftime("%Y-%m-%d")

    chart = (
        alt.Chart(melted)
        .mark_line(point=alt.OverlayMarkDef(filled=True, size=68), strokeWidth=2.5, interpolate="monotone")
        .encode(
            x=alt.X("week_start:T", title="Week Starting", axis=alt.Axis(format="%b %d")),
            y=alt.Y("days:Q", title="Transit Time (Days)", scale=alt.Scale(zero=True)),
            color=alt.Color(
                "metric_label:N",
                title="Metric",
                scale=alt.Scale(
                    domain=["Avg Transit Days", "P95 Transit Days"],
                    range=[COLOR_PINE, COLOR_TERRACOTTA],
                ),
                legend=alt.Legend(orient="top"),
            ),
            tooltip=[
                alt.Tooltip("week_label:N", title="Week"),
                alt.Tooltip("metric_label:N", title="Metric"),
                alt.Tooltip("days:Q", title="Days", format=".2f"),
                alt.Tooltip("delivered_count:Q", title="Delivered", format=","),
            ],
        )
        .properties(height=320)
        .interactive()
    )
    return _apply_chart_theme(chart)


def build_carrier_lane_heatmap(agg_df: pd.DataFrame) -> alt.LayerChart:
    """Carrier x Lane OTD % heatmap in warm terracotta-to-pine palette."""
    plot_df = agg_df.dropna(subset=["otd_rate_pct"]).copy()
    plot_df["otd_label"] = plot_df["otd_rate_pct"].map(lambda v: f"{v:.1f}%")

    base = alt.Chart(plot_df).encode(
        x=alt.X("lane:N", title="Lane", axis=alt.Axis(labelAngle=0, labelAlign="center")),
        y=alt.Y("carrier_code:N", title="Carrier"),
    )

    rects = base.mark_rect(cornerRadius=6, stroke=COLOR_CANVAS, strokeWidth=2.0).encode(
        color=alt.Color(
            "otd_rate_pct:Q",
            title="OTD %",
            scale=alt.Scale(
                domain=[70, OTD_CRITICAL_THRESHOLD_PCT, OTD_WARNING_THRESHOLD_PCT, 98],
                range=[COLOR_TERRACOTTA, COLOR_AMBER, "#E5C98B", COLOR_PINE],
                clamp=True,
            ),
        ),
        tooltip=[
            alt.Tooltip("carrier_code:N", title="Carrier"),
            alt.Tooltip("lane:N", title="Lane"),
            alt.Tooltip("otd_rate_pct:Q", title="OTD %", format=".1f"),
            alt.Tooltip("total_shipments:Q", title="Shipments", format=","),
            alt.Tooltip("avg_transit_days:Q", title="Avg Transit (d)", format=".2f"),
            alt.Tooltip("p95_transit_days:Q", title="P95 Transit (d)", format=".2f"),
            alt.Tooltip("avg_injection_lag_hours:Q", title="Injection Lag (h)", format=".1f"),
        ],
    )

    text = base.mark_text(fontSize=11, fontWeight="bold").encode(
        text="otd_label:N",
        color=alt.condition(
            (alt.datum.otd_rate_pct < 82) | (alt.datum.otd_rate_pct >= 93),
            alt.value("#FAF6EE"),
            alt.value(COLOR_INK),
        ),
    )

    return _apply_chart_theme((rects + text).properties(height=max(250, 44 * max(plot_df["carrier_code"].nunique(), 3))))


def build_hub_lag_chart(hub_lag_df: pd.DataFrame) -> alt.LayerChart:
    """Weekday vs Weekend average hub injection lag with SLA threshold lines."""
    bars = (
        alt.Chart(hub_lag_df)
        .mark_bar(cornerRadiusTopLeft=5, cornerRadiusTopRight=5)
        .encode(
            x=alt.X("hub_code:N", title="Origin Hub", axis=alt.Axis(labelAngle=0)),
            xOffset=alt.XOffset("day_type:N", sort=[DAY_TYPE_WEEKDAY, DAY_TYPE_WEEKEND]),
            y=alt.Y("avg_lag_hours:Q", title="Avg Injection Lag (Hours)", scale=alt.Scale(zero=True)),
            color=alt.Color(
                "day_type:N",
                title="Injection Day",
                scale=alt.Scale(
                    domain=[DAY_TYPE_WEEKDAY, DAY_TYPE_WEEKEND],
                    range=[COLOR_PINE_LIGHT, COLOR_TERRACOTTA],
                ),
                legend=alt.Legend(orient="top"),
            ),
            tooltip=[
                alt.Tooltip("hub_code:N", title="Hub"),
                alt.Tooltip("day_type:N", title="Day Type"),
                alt.Tooltip("avg_lag_hours:Q", title="Avg Lag (h)", format=".1f"),
                alt.Tooltip("median_lag_hours:Q", title="Median Lag (h)", format=".1f"),
                alt.Tooltip("p95_lag_hours:Q", title="P95 Lag (h)", format=".1f"),
                alt.Tooltip("shipments:Q", title="Shipments", format=","),
            ],
        )
    )

    warn_df = pd.DataFrame(
        [{"label": f"Warning ({INJECTION_LAG_THRESHOLD_HOURS:.0f}h)", "value": INJECTION_LAG_THRESHOLD_HOURS, "color": COLOR_WARNING}]
    )
    crit_df = pd.DataFrame(
        [{"label": f"Critical ({INJECTION_LAG_CRITICAL_HOURS:.0f}h)", "value": INJECTION_LAG_CRITICAL_HOURS, "color": COLOR_CRITICAL}]
    )
    labels_df = pd.concat([warn_df, crit_df], ignore_index=True)

    warn_rule = (
        alt.Chart(warn_df)
        .mark_rule(color=COLOR_WARNING, strokeDash=[6, 4], strokeWidth=1.5)
        .encode(y="value:Q", tooltip=[alt.Tooltip("label:N", title="Threshold")])
    )
    crit_rule = (
        alt.Chart(crit_df)
        .mark_rule(color=COLOR_CRITICAL, strokeDash=[6, 4], strokeWidth=1.5)
        .encode(y="value:Q", tooltip=[alt.Tooltip("label:N", title="Threshold")])
    )
    threshold_labels = (
        alt.Chart(labels_df)
        .mark_text(align="right", dx=-4, dy=-6, fontSize=10, fontWeight="bold")
        .encode(x=alt.value("width"), y="value:Q", text="label:N", color=alt.Color("color:N", scale=None))
    )

    return _apply_chart_theme((bars + warn_rule + crit_rule + threshold_labels).properties(height=320))


def build_defect_bar_chart(defect_df: pd.DataFrame) -> alt.LayerChart:
    """Horizontal bar chart of quarantined defect occurrences in terracotta."""
    plot_df = defect_df.copy()
    plot_df["defect_label"] = plot_df["defect_type"].astype(str).str.replace("_", " ").str.capitalize()
    y_order = plot_df.sort_values("count", ascending=False)["defect_label"].tolist()
    base = alt.Chart(plot_df).encode(
        y=alt.Y("defect_label:N", sort=y_order, title=None, axis=alt.Axis(labelLimit=220, labelFontSize=12)),
        x=alt.X("count:Q", title="Defect Occurrences", scale=alt.Scale(zero=True)),
    )

    bars = base.mark_bar(color=COLOR_TERRACOTTA, opacity=0.92, cornerRadiusEnd=6).encode(
        tooltip=[
            alt.Tooltip("defect_label:N", title="Defect Type"),
            alt.Tooltip("count:Q", title="Occurrences", format=","),
            alt.Tooltip("pct_of_quarantined:Q", title="% of Quarantined Rows", format=".1f"),
        ]
    )
    labels = base.mark_text(align="left", dx=6, fontSize=11, fontWeight="bold", color=COLOR_INK).encode(
        text=alt.Text("count:Q", format=",")
    )

    return _apply_chart_theme((bars + labels).properties(height=max(240, 42 * max(len(plot_df), 4))))


# ---------------------------------------------------------------------------
# Missing DB Onboarding
# ---------------------------------------------------------------------------
def _run_sample_pipeline(db_path: Path) -> None:
    """Execute the CLI pipeline against the sample dataset and rerun UI."""
    cmd = [sys.executable, "-m", "src.cli", "--input", str(DEFAULT_SAMPLE_CSV)]
    if db_path.resolve() != DEFAULT_DB_PATH.resolve():
        cmd.extend(["--db-path", str(db_path)])

    with st.status("Running pipeline on sample dataset…", expanded=True) as status:
        st.code(" ".join(cmd), language="bash")
        try:
            proc = subprocess.run(cmd, capture_output=True, text=True, check=False, timeout=180)
        except Exception as exc:  # noqa: BLE001
            status.update(label="Failed to launch pipeline", state="error")
            st.error(f"Could not execute pipeline command: {exc}")
            return

        if proc.stdout:
            st.code(proc.stdout.strip(), language="text")
        if proc.returncode != 0:
            status.update(label=f"Pipeline exited with code {proc.returncode}", state="error")
            if proc.stderr:
                st.error(proc.stderr.strip())
            return

        status.update(label="Sample pipeline completed!", state="complete")

    load_warehouse_data.clear()
    st.rerun()


def render_missing_db_state(db_path: Path) -> None:
    """Show onboarding instructions styled in the warm editorial theme."""
    st.markdown(
        _html(
            """
            <div class="page-heading">CarrierOps <em>Monitor</em></div>
            <div class="page-sub">DuckDB warehouse has not been generated yet. Run the pipeline below to populate live carrier KPIs.</div>
            """
        ),
        unsafe_allow_html=True,
    )
    st.warning(f"DuckDB warehouse not found at `{db_path}`.")
    st.code(
        "# Quick demo on tracked sample dataset\n"
        "python -m src.cli --input data/sample/shipments_sample.csv\n\n"
        "# Full 24,000-row 12-week simulation + pipeline\n"
        "python scripts/generate_shipments.py && python -m src.cli --input data/raw/shipments.csv",
        language="bash",
    )

    if DEFAULT_SAMPLE_CSV.exists():
        st.info(f"Sample dataset detected at `{DEFAULT_SAMPLE_CSV}`.")
        if st.button("Run Pipeline on Sample Dataset", type="primary", icon=":material/play_arrow:"):
            _run_sample_pipeline(db_path)


# ---------------------------------------------------------------------------
# View 1: Editorial Bento Overview (Centralpinhal-inspired layout)
# ---------------------------------------------------------------------------
def _sort_alerts_df(alerts_df: pd.DataFrame) -> pd.DataFrame:
    if alerts_df.empty:
        return alerts_df
    work = alerts_df.copy()
    sev_col = "severity_norm" if "severity_norm" in work.columns else "severity"
    sev_rank = {"CRITICAL": 0, "WARNING": 1}
    work["_sev_rank"] = work[sev_col].astype(str).str.upper().map(lambda s: sev_rank.get(s, 2))
    sort_cols = ["_sev_rank"]
    sort_asc = [True]
    if "week_start" in work.columns:
        sort_cols.append("week_start")
        sort_asc.append(False)
    if "delta_value" in work.columns:
        work["_abs_delta"] = work["delta_value"].abs().fillna(0.0)
        sort_cols.append("_abs_delta")
        sort_asc.append(False)
    return work.sort_values(sort_cols, ascending=sort_asc).drop(
        columns=[c for c in ("_sev_rank", "_abs_delta") if c in work.columns]
    )


def render_overview_bento(
    weekly_df: pd.DataFrame,
    filtered_kpi_df: pd.DataFrame,
    filtered_clean_df: pd.DataFrame,
    filtered_alerts_df: pd.DataFrame,
    scope_alerts: pd.DataFrame,
    is_latest_week_scope: bool,
    quarantine_df: pd.DataFrame,
    scorecard_df: pd.DataFrame,
    direction_label: str,
) -> None:
    """Signature editorial bento dashboard adapted to Carrier Operations."""
    if weekly_df.empty:
        st.info("No KPI snapshot rows match the current filters.")
        return

    latest = weekly_df.iloc[-1]
    prior = weekly_df.iloc[-2] if len(weekly_df) >= 2 else None
    latest_week_ts = pd.Timestamp(latest["week_start"])
    latest_week_str = latest_week_ts.strftime("%Y-%m-%d")

    active_count = len(scope_alerts)
    crit_count = (
        int((scope_alerts["severity_norm"] == "CRITICAL").sum())
        if not scope_alerts.empty and "severity_norm" in scope_alerts.columns
        else 0
    )
    warn_count = max(0, active_count - crit_count)

    # Scorecard numbers (batch-level, unfiltered)
    sc_total = int(scorecard_df.iloc[0].get("total_rows", 0)) if not scorecard_df.empty else len(filtered_clean_df)
    sc_clean = int(scorecard_df.iloc[0].get("clean_row_count", 0)) if not scorecard_df.empty else len(filtered_clean_df)
    sc_quar = int(scorecard_df.iloc[0].get("quarantined_row_count", 0)) if not scorecard_df.empty else len(quarantine_df)
    sc_comp = float(scorecard_df.iloc[0].get("completeness_pct", 100.0)) if not scorecard_df.empty else 100.0
    sc_val = float(scorecard_df.iloc[0].get("validity_pct", 100.0)) if not scorecard_df.empty else 100.0
    sc_uniq = float(scorecard_df.iloc[0].get("uniqueness_pct", 100.0)) if not scorecard_df.empty else 100.0
    gate_pass_pct = (sc_clean / sc_total * 100.0) if sc_total > 0 else 100.0

    # Dynamic scope context chips (distinct from cards below)
    carrier_scope_cnt = (
        int(filtered_kpi_df["carrier_code"].nunique())
        if not filtered_kpi_df.empty and "carrier_code" in filtered_kpi_df.columns
        else 0
    )
    lane_scope_cnt = (
        int(filtered_kpi_df["lane"].nunique())
        if not filtered_kpi_df.empty and "lane" in filtered_kpi_df.columns
        else 0
    )
    week_scope_cnt = len(weekly_df)

    # --- ROW 1: Panoramic Hero Banner ---
    banner_uri = _load_hero_banner_data_uri()
    if banner_uri:
        banner_bg = (
            f"background-image: linear-gradient(90deg, rgba(241,236,224,0.98) 0%, "
            f"rgba(241,236,224,0.94) 45%, rgba(241,236,224,0.42) 64%, rgba(241,236,224,0.0) 82%), "
            f"url('{banner_uri}');"
        )
    else:
        banner_bg = "background: linear-gradient(120deg, #F1ECE0 0%, #E7DFCE 100%);"

    otd_str = _fmt_num(latest["otd_rate_pct"], ".1f", "%")
    otd_delta_str = ""
    if prior is not None and pd.notna(latest["otd_rate_pct"]) and pd.notna(prior["otd_rate_pct"]):
        diff = float(latest["otd_rate_pct"]) - float(prior["otd_rate_pct"])
        otd_delta_str = f" &middot; {diff:+.2f} pp WoW"

    alert_scope_phrase = "" if is_latest_week_scope else " in filtered scope"
    direction_display = _format_direction(direction_label)

    st.markdown(
        _html(
            f"""
            <div class="hero-banner" style="{banner_bg}">
              <div class="hero-inner">
                <div class="hero-eyebrow">CARRIER OPS &nbsp;/&nbsp; OVERVIEW &nbsp;&middot;&nbsp; WEEK OF {_esc(latest_week_str)} &nbsp;&middot;&nbsp; {_esc(direction_display.upper())}</div>
                <div class="hero-title">Network Watch, <em>European Lanes</em></div>
                <div class="hero-copy">
                  {int(latest["total_shipments"]):,} shipments this week with {otd_str} on-time delivery,
                  {crit_count} critical deviations and {warn_count} warnings{alert_scope_phrase},
                  and {sc_quar:,} quarantined rows held at the batch quality gate.
                </div>
                <div class="hero-chips">
                  <span class="hero-chip"><strong>{carrier_scope_cnt}</strong> Carrier{"s" if carrier_scope_cnt != 1 else ""}</span>
                  <span class="hero-chip"><strong>{lane_scope_cnt}</strong> Lane{"s" if lane_scope_cnt != 1 else ""}</span>
                  <span class="hero-chip"><strong>{week_scope_cnt}</strong> Wk{"s" if week_scope_cnt != 1 else ""}</span>
                  <span class="hero-chip"><strong>{gate_pass_pct:.1f}%</strong> Gate Pass</span>
                </div>
              </div>
            </div>
            """
        ),
        unsafe_allow_html=True,
    )

    # --- ROW 2: Pure CSS Grid Feature Bento (Terracotta | Forest Pine | Calendar) ---
    bar_svg = _build_bar_svg(weekly_df)
    top_risk_text = "All lanes healthy"
    if not scope_alerts.empty:
        top_row = scope_alerts.iloc[0]
        top_risk_text = f"Top: {top_row.get('carrier_code', '')} {top_row.get('lane', '')}"
    count_unit = f"{crit_count} crit · {warn_count} warn · this wk" if is_latest_week_scope else f"{crit_count} crit · {warn_count} warn"

    card_risk_html = f"""
    <div class="bento-card bento-terracotta">
      <div>
        <div class="bento-header">
          <span class="bento-title-serif">SLA Risk &amp; Lag</span>
          <span class="bento-eyebrow">WK {_esc(latest_week_ts.strftime("%b %d").upper())}</span>
        </div>
        <div class="hero-stat-row">
          <span class="hero-stat-lg">{active_count}</span>
          <span class="hero-stat-unit">{_esc(count_unit)}</span>
        </div>
        <div class="mini-metrics-row">
          <div>
            <div class="mini-metric-val">{_fmt_num(latest["avg_injection_lag_hours"], ".1f", " h")}</div>
            <div class="mini-metric-lbl">Avg Inj. Lag</div>
          </div>
          <div>
            <div class="mini-metric-val">{int(latest["delayed_count"]):,}</div>
            <div class="mini-metric-lbl">Delayed</div>
          </div>
          <div>
            <div class="mini-metric-val">{int(latest["lost_claim_count"]):,}</div>
            <div class="mini-metric-lbl">Claims</div>
          </div>
        </div>
      </div>
      <div>
        <div style="margin-top:0.5rem;">{bar_svg}</div>
        <div class="bento-footer-note">
          <span style="white-space:nowrap;"><span class="tiny-dot" style="background:#FAF6EE;margin-right:4px;"></span>Delayed trend</span>
          <span style="white-space:nowrap;"><strong>{_esc(top_risk_text)}</strong></span>
        </div>
      </div>
    </div>
    """

    spark_svg = _build_sparkline_svg(weekly_df)
    latest_otd_val = float(latest["otd_rate_pct"]) if pd.notna(latest["otd_rate_pct"]) else float("nan")
    floor_dot_color = COLOR_SAGE_DOT if (not np.isnan(latest_otd_val) and latest_otd_val >= OTD_WARNING_THRESHOLD_PCT) else "#F2CAA2"
    card_otd_html = f"""
    <div class="bento-card bento-pine">
      <div>
        <div class="bento-header">
          <span class="bento-title-serif">Network OTD</span>
          <span class="bento-eyebrow">LAST {len(weekly_df)} WEEKS</span>
        </div>
        <div class="hero-stat-row">
          <span class="hero-stat-lg">{otd_str}</span>
          <span class="hero-stat-unit">on-time delivery</span>
        </div>
        <div style="margin-top:0.2rem;">{spark_svg}</div>
      </div>
      <div>
        <div class="mini-metrics-row" style="margin-top:0.25rem;">
          <div>
            <div class="mini-metric-val">{int(latest["delivered_count"]):,}</div>
            <div class="mini-metric-lbl">Delivered</div>
          </div>
          <div>
            <div class="mini-metric-val">{_fmt_num(latest["first_attempt_success_pct"], ".1f", "%")}</div>
            <div class="mini-metric-lbl">1st Attempt</div>
          </div>
          <div>
            <div class="mini-metric-val">{_fmt_num(latest["p95_transit_days"], ".2f", " d")}</div>
            <div class="mini-metric-lbl">P95 Transit</div>
          </div>
        </div>
        <div class="bento-footer-note">
          <span style="white-space:nowrap;">Avg transit: {_fmt_num(latest["avg_transit_days"], ".2f", "d")}{otd_delta_str}</span>
          <span style="color:{floor_dot_color};white-space:nowrap;">&#9679; SLA floor {OTD_WARNING_THRESHOLD_PCT:.0f}%</span>
        </div>
      </div>
    </div>
    """

    card_cal_html = _build_calendar_card_html(
        latest_week_ts,
        filtered_alerts_df,
        filtered_clean_df,
        int(latest["total_shipments"]),
        active_count,
        is_latest_week_scope,
    )

    st.markdown(
        _html(f'<div class="bento-grid-top">{card_risk_html}{card_otd_html}{card_cal_html}</div>'),
        unsafe_allow_html=True,
    )

    # --- ROW 3: Pure CSS Grid Lower Bento (Deviations | Lane Radar | Quality Gate) ---
    owner_cnt = int(scope_alerts["owner_category"].nunique()) if not scope_alerts.empty and "owner_category" in scope_alerts.columns else 0
    lane_cnt = int(scope_alerts["lane"].nunique()) if not scope_alerts.empty and "lane" in scope_alerts.columns else 0
    items_html: list[str] = []
    if scope_alerts.empty:
        items_html.append(
            '<div class="feed-item"><div class="feed-main">'
            '<div class="feed-title" style="color:#2F4529;">All lanes operating within SLA thresholds.</div>'
            '<div class="feed-sub">No active deviation alerts require follow-up.</div>'
            "</div></div>"
        )
    else:
        for row in scope_alerts.head(4).to_dict(orient="records"):
            sev = str(row.get("severity_norm", row.get("severity", ""))).upper()
            dot_cls = "sev-dot-crit" if sev == "CRITICAL" else "sev-dot-warn"
            tag_cls = "tag-crit" if sev == "CRITICAL" else "tag-warn"
            carrier = _esc(row.get("carrier_code", ""))
            lane = _esc(row.get("lane", ""))
            row_dir = _esc(_format_direction(row.get("direction", "")))
            atype = _esc(row.get("alert_type", ""))
            metric_name = row.get("metric_name", "")
            cur = _format_metric_value(row.get("current_value"), metric_name)
            base = _format_metric_value(row.get("baseline_mean"), metric_name)
            owner = _esc(row.get("owner_category", "Ops"))
            items_html.append(
                f'<div class="feed-item">'
                f'<div class="sev-dot {dot_cls}" aria-hidden="true"></div>'
                f'<div class="feed-main">'
                f'<div class="feed-title">{carrier} &middot; {lane} &middot; {row_dir}</div>'
                f'<div class="feed-sub"><span class="{tag_cls}">{_esc(sev)} &middot; {atype}</span>'
                f"{_esc(cur)} vs {_esc(base)} &middot; {owner}</div>"
                f"</div></div>"
            )

    owner_lbl = "Owner" if owner_cnt == 1 else "Owners"
    lane_lbl = "Lane" if lane_cnt == 1 else "Lanes"
    dev_pill = f"{active_count} THIS WEEK" if is_latest_week_scope else f"{crit_count} CRIT"
    card_dev_html = f"""
    <div class="bento-card bento-light">
      <div>
        <div class="bento-header">
          <span class="bento-title-serif">Active Deviations</span>
          <span class="bento-pill-dark">{_esc(dev_pill)}</span>
        </div>
        <div class="counter-strip">
          <div><div class="counter-num">{crit_count}</div><div class="counter-lbl"><span class="tiny-dot" style="background:#9B411C;"></span>Critical</div></div>
          <div><div class="counter-num">{warn_count}</div><div class="counter-lbl"><span class="tiny-dot" style="background:#B05719;"></span>Warning</div></div>
          <div><div class="counter-num">{owner_cnt}</div><div class="counter-lbl"><span class="tiny-dot" style="background:#4B6642;"></span>{owner_lbl}</div></div>
          <div><div class="counter-num">{lane_cnt}</div><div class="counter-lbl"><span class="tiny-dot" style="background:#8E8574;"></span>{lane_lbl}</div></div>
        </div>
        {"".join(items_html)}
      </div>
    </div>
    """

    latest_kpi_df = filtered_kpi_df.loc[filtered_kpi_df["week_start"] == latest_week_ts]
    agg_df = aggregate_carrier_lane_week(latest_kpi_df)

    # Compute weekend backlog on the latest week (fallback to filtered window if no weekend rows).
    latest_clean_df = (
        filtered_clean_df.loc[filtered_clean_df["week_start"] == latest_week_ts]
        if not filtered_clean_df.empty and "week_start" in filtered_clean_df.columns
        else filtered_clean_df
    )
    hub_lag_latest_df = compute_hub_daytype_lag(latest_clean_df)
    wknd_latest = (
        hub_lag_latest_df.loc[hub_lag_latest_df["day_type"] == DAY_TYPE_WEEKEND]
        if not hub_lag_latest_df.empty
        else pd.DataFrame()
    )
    if not wknd_latest.empty:
        wknd_row_df = wknd_latest.sort_values("avg_lag_hours", ascending=False).head(1)
        wknd_scope_label = f"Week {latest_week_str}"
    else:
        hub_lag_all_df = compute_hub_daytype_lag(filtered_clean_df)
        wknd_all = (
            hub_lag_all_df.loc[hub_lag_all_df["day_type"] == DAY_TYPE_WEEKEND]
            if not hub_lag_all_df.empty
            else pd.DataFrame()
        )
        wknd_row_df = wknd_all.sort_values("avg_lag_hours", ascending=False).head(1)
        wknd_scope_label = "Filtered window"

    radar_rows: list[str] = []
    if not agg_df.empty:
        worst_lanes = agg_df.sort_values("otd_rate_pct", ascending=True).head(3)
        for row in worst_lanes.to_dict(orient="records"):
            otd_v = float(row["otd_rate_pct"]) if pd.notna(row["otd_rate_pct"]) else float("nan")
            badge_cls = "tag-crit" if otd_v < OTD_CRITICAL_THRESHOLD_PCT else ("tag-warn" if otd_v < OTD_WARNING_THRESHOLD_PCT else "tag-pine")
            radar_rows.append(
                f'<div class="feed-item">'
                f'<div class="feed-main">'
                f'<div class="feed-title">{_esc(row["carrier_code"])} &middot; {_esc(row["lane"])}</div>'
                f'<div class="feed-sub">{int(row["total_shipments"]):,} parcels &middot; '
                f'Transit {_fmt_num(row["avg_transit_days"], ".2f", "d")} &middot; '
                f'Lag {_fmt_num(row["avg_injection_lag_hours"], ".1f", "h")}</div>'
                f"</div>"
                f'<span class="{badge_cls}" style="align-self:center;margin:0;">{_fmt_num(otd_v, ".1f", "%")} OTD</span>'
                f"</div>"
            )

    if not wknd_row_df.empty:
        for row in wknd_row_df.to_dict(orient="records"):
            lag_v = float(row["avg_lag_hours"])
            badge_cls = "tag-crit" if lag_v >= INJECTION_LAG_CRITICAL_HOURS else ("tag-warn" if lag_v >= INJECTION_LAG_THRESHOLD_HOURS else "tag-pine")
            sev_prefix = "CRITICAL · " if lag_v >= INJECTION_LAG_CRITICAL_HOURS else ("WARN · " if lag_v >= INJECTION_LAG_THRESHOLD_HOURS else "")
            radar_rows.append(
                f'<div class="feed-item">'
                f'<div class="feed-main">'
                f'<div class="feed-title">{_esc(row["hub_code"])} &middot; Weekend Backlog</div>'
                f'<div class="feed-sub">{_esc(wknd_scope_label)} &middot; Sat/Sun injections ({int(row["shipments"]):,}) &middot; P95 {_fmt_num(row["p95_lag_hours"], ".1f", "h")}</div>'
                f"</div>"
                f'<span class="{badge_cls}" style="align-self:center;margin:0;">{sev_prefix}{lag_v:.1f}h avg</span>'
                f"</div>"
            )

    if not radar_rows:
        radar_rows.append('<div class="feed-item"><div class="feed-sub">No lane telemetry available.</div></div>')

    radar_sub_dir = "Combined directions" if direction_label == "All" else _format_direction(direction_label)
    card_radar_html = f"""
    <div class="bento-card bento-light">
      <div>
        <div class="bento-header">
          <span class="bento-title-serif">Lane &amp; Hub Radar</span>
          <span class="bento-pill-dark">WATCHLIST</span>
        </div>
        <div class="bento-eyebrow" style="color:#5C564B;opacity:1;margin-bottom:0.48rem;">
          {_esc(radar_sub_dir)} &middot; Week {_esc(latest_week_str)}
        </div>
        {"".join(radar_rows)}
      </div>
    </div>
    """

    defect_df = parse_defect_breakdown(quarantine_df, scorecard_df)
    chips: list[str] = []
    for row in defect_df.head(5).to_dict(orient="records"):
        short_name = str(row["defect_type"]).replace("_", " ")
        chips.append(
            f'<span class="defect-chip">{_esc(short_name)} <strong>{int(row["count"]):,}</strong></span>'
        )
    if not chips:
        chips.append('<span class="defect-chip">Zero defects detected</span>')

    card_dq_html = f"""
    <div class="bento-card bento-light">
      <div>
        <div class="bento-header">
          <span class="bento-title-serif">Data Quality Gate</span>
          <span class="bento-pill-dark">{"CLEAN" if sc_quar == 0 else "GATED"}</span>
        </div>
        <div class="counter-strip">
          <div><div class="counter-num">{sc_comp:.1f}%</div><div class="counter-lbl"><span class="tiny-dot" style="background:#2F4529;"></span>Complete</div></div>
          <div><div class="counter-num">{sc_val:.1f}%</div><div class="counter-lbl"><span class="tiny-dot" style="background:#9B411C;"></span>Valid</div></div>
          <div><div class="counter-num">{sc_uniq:.1f}%</div><div class="counter-lbl"><span class="tiny-dot" style="background:#B05719;"></span>Unique</div></div>
        </div>
        <div class="bento-eyebrow" style="color:#5C564B;opacity:1;">DEFECT BREAKDOWN</div>
        <div class="defect-chip-wrap">{"".join(chips)}</div>
      </div>
      <div>
        <div class="dq-highlight-bar">
          <span><strong>{sc_clean:,}</strong> clean of {sc_total:,}</span>
          <span style="color:#9B411C;font-weight:700;">{sc_quar:,} quarantined</span>
        </div>
        <div class="dq-scope-note">Batch-level (unfiltered)</div>
      </div>
    </div>
    """

    st.markdown(
        _html(f'<div class="bento-grid-bottom">{card_dev_html}{card_radar_html}{card_dq_html}</div>'),
        unsafe_allow_html=True,
    )

    # Real interactive quick-nav buttons aligned directly beneath the grid
    nav_c1, nav_c2, nav_c3 = st.columns([1.08, 1.16, 0.96], gap="small")
    with nav_c1:
        st.button(
            "View full deviations queue →",
            key="nav_btn_deviations",
            width="stretch",
            on_click=_set_nav_page,
            args=(NAV_DEVIATIONS,),
        )
    with nav_c2:
        st.button(
            "Open analytics & trends →",
            key="nav_btn_analytics",
            width="stretch",
            on_click=_set_nav_page,
            args=(NAV_ANALYTICS,),
        )
    with nav_c3:
        st.button(
            "Inspect quality gate →",
            key="nav_btn_quality",
            width="stretch",
            on_click=_set_nav_page,
            args=(NAV_QUALITY,),
        )


# ---------------------------------------------------------------------------
# View 2: Analytics & Trends (Interactive Altair)
# ---------------------------------------------------------------------------
def render_analytics_view(
    weekly_df: pd.DataFrame,
    filtered_kpi_df: pd.DataFrame,
    filtered_clean_df: pd.DataFrame,
) -> None:
    st.markdown(
        _html(
            """
            <div class="page-heading">Analytics &amp; <em>Weekly Trends</em></div>
            <div class="page-sub">Interactive SLA, transit latency, Carrier × Lane matrix, and hub injection diagnostics.</div>
            """
        ),
        unsafe_allow_html=True,
    )
    if weekly_df.empty:
        st.info("No KPI data available for the selected filters.")
        return

    chart_col1, chart_col2 = st.columns(2, gap="small")
    with chart_col1:
        st.markdown('<div class="section-card-title">Weekly OTD % Trend</div>', unsafe_allow_html=True)
        st.caption(
            f"Dashed lines mark Warning ({OTD_WARNING_THRESHOLD_PCT:.0f}%) and Critical ({OTD_CRITICAL_THRESHOLD_PCT:.0f}%) SLA thresholds."
        )
        st.altair_chart(build_otd_trend_chart(weekly_df), width="stretch")

    with chart_col2:
        st.markdown('<div class="section-card-title">Weekly Transit Time Trend</div>', unsafe_allow_html=True)
        st.caption("Average vs 95th-percentile pallet-injection-to-delivery duration across filtered lanes.")
        st.altair_chart(build_transit_trend_chart(weekly_df), width="stretch")

    st.divider()

    latest_week_ts = weekly_df["week_start"].max()
    latest_kpi_df = filtered_kpi_df.loc[filtered_kpi_df["week_start"] == latest_week_ts]
    agg_df = aggregate_carrier_lane_week(latest_kpi_df)

    st.markdown(
        f'<div class="section-card-title">Carrier × Lane Performance — Week of {latest_week_ts.strftime("%Y-%m-%d")}</div>',
        unsafe_allow_html=True,
    )
    if agg_df.empty:
        st.info("No Carrier × Lane records for the latest filtered week.")
    else:
        st.altair_chart(build_carrier_lane_heatmap(agg_df), width="stretch")
        with st.expander("View detailed Carrier × Lane table", expanded=False):
            display_df = agg_df.sort_values("otd_rate_pct", ascending=True).copy()
            st.dataframe(
                display_df,
                width="stretch",
                hide_index=True,
                column_config={
                    "carrier_code": st.column_config.TextColumn("Carrier"),
                    "lane": st.column_config.TextColumn("Lane"),
                    "total_shipments": st.column_config.NumberColumn("Shipments", format="%d"),
                    "delivered_count": st.column_config.NumberColumn("Delivered", format="%d"),
                    "lost_claim_count": st.column_config.NumberColumn("Lost Claims", format="%d"),
                    "otd_rate_pct": st.column_config.ProgressColumn("OTD %", format="%.1f%%", min_value=0, max_value=100),
                    "first_attempt_success_pct": st.column_config.NumberColumn("1st Attempt %", format="%.1f%%"),
                    "avg_injection_lag_hours": st.column_config.NumberColumn("Avg Inj. Lag (h)", format="%.1f"),
                    "avg_transit_days": st.column_config.NumberColumn("Avg Transit (d)", format="%.2f"),
                    "p95_transit_days": st.column_config.NumberColumn("P95 Transit (d)", format="%.2f"),
                },
            )

    st.divider()

    st.markdown('<div class="section-card-title">Hub Injection Lag: Weekday vs Weekend</div>', unsafe_allow_html=True)
    st.caption("Compares pallet-injection-to-carrier-handover lag across hubs to surface weekend backlogs (e.g., HUB_BER_02).")
    hub_lag_df = compute_hub_daytype_lag(filtered_clean_df)
    if hub_lag_df.empty:
        st.info("No injection timestamp records available to compute weekday vs weekend hub lag.")
    else:
        weekend_breaches = hub_lag_df.loc[
            (hub_lag_df["day_type"] == DAY_TYPE_WEEKEND)
            & (hub_lag_df["avg_lag_hours"] >= INJECTION_LAG_THRESHOLD_HOURS)
        ]
        if not weekend_breaches.empty:
            hubs_text = ", ".join(
                f"**{row.hub_code}** ({row.avg_lag_hours:.1f}h avg, {row.p95_lag_hours:.1f}h P95)"
                for row in weekend_breaches.itertuples(index=False)
            )
            st.warning(f"Weekend injection backlog detected exceeding {INJECTION_LAG_THRESHOLD_HOURS:.0f}h: {hubs_text}.")

        lag_col, table_col = st.columns([1.25, 1.05])
        with lag_col:
            st.altair_chart(build_hub_lag_chart(hub_lag_df), width="stretch")
        with table_col:
            hub_lag_table = hub_lag_df.copy()
            hub_lag_table["day_type"] = hub_lag_table["day_type"].replace(
                {DAY_TYPE_WEEKDAY: "Weekday", DAY_TYPE_WEEKEND: "Weekend"}
            )
            st.dataframe(
                hub_lag_table,
                width="stretch",
                hide_index=True,
                column_config={
                    "hub_code": st.column_config.TextColumn("Hub"),
                    "day_type": st.column_config.TextColumn("Type"),
                    "shipments": st.column_config.NumberColumn("N", format="%d"),
                    "avg_lag_hours": st.column_config.NumberColumn("Avg (h)", format="%.1f"),
                    "median_lag_hours": st.column_config.NumberColumn("Med (h)", format="%.1f"),
                    "p95_lag_hours": st.column_config.NumberColumn("P95 (h)", format="%.1f"),
                },
            )


# ---------------------------------------------------------------------------
# View 3: Active Deviations & Claims Queue
# ---------------------------------------------------------------------------
def render_deviations_view(
    filtered_alerts_df: pd.DataFrame,
    filtered_clean_df: pd.DataFrame,
) -> None:
    st.markdown(
        _html(
            """
            <div class="page-heading">Deviations &amp; <em>Follow-Up Queue</em></div>
            <div class="page-sub">Prioritized carrier escalations, inbound scan lag checks, and lost claims register.</div>
            """
        ),
        unsafe_allow_html=True,
    )

    if filtered_alerts_df.empty:
        st.success("No deviation alerts triggered for the current filters.")
    else:
        ctrl1, ctrl2, ctrl3 = st.columns([1.0, 1.4, 1.0])
        with ctrl1:
            sev_options = sorted(filtered_alerts_df["severity_norm"].dropna().unique().tolist())
            selected_sev = st.multiselect(
                "Severity",
                options=sev_options,
                default=[],
                placeholder="All severities",
                key="alerts_severity_filter",
            )
        with ctrl2:
            owner_options = (
                sorted(filtered_alerts_df["owner_category"].dropna().astype(str).unique().tolist())
                if "owner_category" in filtered_alerts_df.columns
                else []
            )
            selected_owners = st.multiselect(
                "Owner Category",
                options=owner_options,
                default=[],
                placeholder="All owners",
                key="alerts_owner_filter",
            )
        with ctrl3:
            queue_scope = st.radio(
                "Alert Scope",
                options=["All filtered weeks", "Latest week only"],
                index=1,
                horizontal=False,
                key="alerts_scope_toggle",
            )

        queue_df = filtered_alerts_df.copy()
        if selected_sev:
            queue_df = queue_df.loc[queue_df["severity_norm"].isin(selected_sev)]
        if selected_owners and "owner_category" in queue_df.columns:
            queue_df = queue_df.loc[queue_df["owner_category"].astype(str).isin(selected_owners)]
        if queue_scope == "Latest week only" and "week_start" in queue_df.columns and not queue_df.empty:
            queue_df = queue_df.loc[queue_df["week_start"] == queue_df["week_start"].max()]

        queue_df = _sort_alerts_df(queue_df).drop(columns=["severity_norm"], errors="ignore")
        crit_cnt = int((queue_df["severity"].astype(str).str.upper() == "CRITICAL").sum()) if not queue_df.empty else 0
        warn_cnt = int((queue_df["severity"].astype(str).str.upper() == "WARNING").sum()) if not queue_df.empty else 0

        m1, m2, m3, dl_col = st.columns([1, 1, 1, 1.2], vertical_alignment="bottom")
        m1.metric("Queue Items", len(queue_df), border=True)
        m2.metric("Critical", crit_cnt, border=True)
        m3.metric("Warning", warn_cnt, border=True)
        with dl_col:
            st.download_button(
                label="Download Queue CSV",
                data=df_to_csv_bytes(queue_df),
                file_name="deviation_followup_queue.csv",
                mime="text/csv",
                width="stretch",
                disabled=queue_df.empty,
                icon=":material/download:",
            )

        if queue_df.empty:
            st.info("No alerts match the selected severity/owner filters.")
        else:
            def _style_severity(val: Any) -> str:
                upper = str(val).upper()
                if upper == "CRITICAL":
                    return "background-color: #F6DDD2; color: #9B411C; font-weight: 700;"
                if upper == "WARNING":
                    return "background-color: #FBEAD1; color: #9A5513; font-weight: 600;"
                return ""

            display_queue = queue_df.copy()
            if "week_start" in display_queue.columns:
                display_queue["week_start"] = pd.to_datetime(display_queue["week_start"]).dt.strftime("%Y-%m-%d")
            if "metric_name" in display_queue.columns:
                display_queue["metric_name"] = display_queue["metric_name"].map(_format_metric_label)
            if "direction" in display_queue.columns:
                display_queue["direction"] = display_queue["direction"].map(_format_direction)

            preview_order = [
                "severity",
                "carrier_code",
                "lane",
                "direction",
                "alert_type",
                "metric_name",
                "current_value",
                "baseline_mean",
                "delta_value",
                "owner_category",
                "recommended_action",
            ]
            if queue_scope != "Latest week only":
                preview_order = ["week_start", *preview_order]
            preview_cols = [c for c in preview_order if c in display_queue.columns]
            display_queue_preview = display_queue[preview_cols]

            styled = (
                display_queue_preview.style.map(_style_severity, subset=["severity"])
                if "severity" in display_queue_preview.columns
                else display_queue_preview.style
            )
            st.dataframe(
                styled,
                width="stretch",
                hide_index=True,
                column_config={
                    "week_start": st.column_config.TextColumn("Week"),
                    "severity": st.column_config.TextColumn("Sev"),
                    "carrier_code": st.column_config.TextColumn("Carrier"),
                    "lane": st.column_config.TextColumn("Lane"),
                    "direction": st.column_config.TextColumn("Dir"),
                    "alert_type": st.column_config.TextColumn("Alert"),
                    "metric_name": st.column_config.TextColumn("Metric"),
                    "current_value": st.column_config.NumberColumn("Cur", format="%.2f"),
                    "baseline_mean": st.column_config.NumberColumn("Base", format="%.2f"),
                    "delta_value": st.column_config.NumberColumn("Δ", format="%+.2f"),
                    "owner_category": st.column_config.TextColumn("Owner"),
                    "recommended_action": st.column_config.TextColumn("Action", width="medium"),
                },
            )

    st.divider()

    claims_df = (
        filtered_clean_df.loc[filtered_clean_df["parcel_status"].astype(str) == "lost_claim"].copy()
        if not filtered_clean_df.empty and "parcel_status" in filtered_clean_df.columns
        else pd.DataFrame()
    )
    claim_count = len(claims_df)
    with st.expander(f"Lost Claims Log ({claim_count:,} parcels)", expanded=True if claim_count <= 400 else False):
        if claims_df.empty:
            st.info("No `lost_claim` parcels in the current filtered slice.")
        else:
            preferred_cols = [
                "week_start",
                "shipment_id",
                "tracking_number",
                "carrier_code",
                "direction",
                "lane",
                "hub_code",
                "pallet_injected_at",
                "carrier_handed_over_at",
                "weight_kg",
                "promised_sla_days",
                "parcel_status",
            ]
            csv_cols = [c for c in preferred_cols if c in claims_df.columns]
            extra_cols = [c for c in claims_df.columns if c not in csv_cols]
            claims_csv = claims_df[csv_cols + extra_cols].sort_values(
                by=[c for c in ("week_start", "carrier_code") if c in csv_cols],
                ascending=False,
            )
            st.download_button(
                label="Download Lost Claims CSV",
                data=df_to_csv_bytes(claims_csv),
                file_name="lost_claims_log.csv",
                mime="text/csv",
                icon=":material/download:",
            )
            triage_order = [
                "week_start",
                "shipment_id",
                "carrier_code",
                "direction",
                "lane",
                "hub_code",
                "pallet_injected_at",
                "promised_sla_days",
                "weight_kg",
            ]
            triage_cols = [c for c in triage_order if c in claims_csv.columns]
            claims_view = claims_csv[triage_cols].copy()
            if "week_start" in claims_view.columns:
                claims_view["week_start"] = pd.to_datetime(claims_view["week_start"]).dt.strftime("%Y-%m-%d")
            if "direction" in claims_view.columns:
                claims_view["direction"] = claims_view["direction"].map(_format_direction)
            st.dataframe(
                claims_view,
                width="stretch",
                hide_index=True,
                column_config={
                    "week_start": st.column_config.TextColumn("Week"),
                    "shipment_id": st.column_config.TextColumn("Shipment ID"),
                    "carrier_code": st.column_config.TextColumn("Carrier"),
                    "direction": st.column_config.TextColumn("Dir"),
                    "lane": st.column_config.TextColumn("Lane"),
                    "hub_code": st.column_config.TextColumn("Hub"),
                    "pallet_injected_at": st.column_config.DatetimeColumn("Injected", format="YYYY-MM-DD HH:mm"),
                    "promised_sla_days": st.column_config.NumberColumn("SLA (d)", format="%d"),
                    "weight_kg": st.column_config.NumberColumn("Weight (kg)", format="%.2f"),
                },
            )


# ---------------------------------------------------------------------------
# View 4: Data Quality Scorecard & Quarantine Explorer
# ---------------------------------------------------------------------------
def render_quality_view(
    quarantine_df: pd.DataFrame,
    scorecard_df: pd.DataFrame,
) -> None:
    st.markdown(
        _html(
            """
            <div class="page-heading">Data Quality <em>Scorecard</em></div>
            <div class="page-sub">Batch validation gate metrics computed prior to DuckDB KPI aggregation.</div>
            """
        ),
        unsafe_allow_html=True,
    )
    st.caption("Batch-level (unfiltered) — reflects the entire ingested batch before sidebar lane filters.")

    if scorecard_df.empty:
        st.info("No `dq_scorecard` data found in the warehouse.")
    else:
        sc = scorecard_df.iloc[0]
        total_v = f"{int(sc.get('total_rows', 0) or 0):,}"
        clean_v = f"{int(sc.get('clean_row_count', 0) or 0):,}"
        quar_v = f"{int(sc.get('quarantined_row_count', 0) or 0):,}"
        comp_v = _fmt_num(float(sc.get("completeness_pct", np.nan)), ".2f", "%")
        val_v = _fmt_num(float(sc.get("validity_pct", np.nan)), ".2f", "%")
        uniq_v = _fmt_num(float(sc.get("uniqueness_pct", np.nan)), ".2f", "%")
        st.markdown(
            _html(
                f"""
                <div class="dq-kpi-grid">
                  <div class="dq-kpi-card">
                    <div class="dq-kpi-label">Total Rows</div>
                    <div class="dq-kpi-value">{_esc(total_v)}</div>
                  </div>
                  <div class="dq-kpi-card dq-kpi-card-pine">
                    <div class="dq-kpi-label">Clean Rows</div>
                    <div class="dq-kpi-value">{_esc(clean_v)}</div>
                  </div>
                  <div class="dq-kpi-card dq-kpi-card-rust">
                    <div class="dq-kpi-label">Quarantined</div>
                    <div class="dq-kpi-value">{_esc(quar_v)}</div>
                  </div>
                  <div class="dq-kpi-card">
                    <div class="dq-kpi-label">Completeness</div>
                    <div class="dq-kpi-value">{_esc(comp_v)}</div>
                  </div>
                  <div class="dq-kpi-card">
                    <div class="dq-kpi-label">Validity</div>
                    <div class="dq-kpi-value">{_esc(val_v)}</div>
                  </div>
                  <div class="dq-kpi-card">
                    <div class="dq-kpi-label">Uniqueness</div>
                    <div class="dq-kpi-value">{_esc(uniq_v)}</div>
                  </div>
                </div>
                """
            ),
            unsafe_allow_html=True,
        )

    st.divider()

    st.markdown('<div class="section-card-title">Quarantined Rows by Defect Type</div>', unsafe_allow_html=True)
    st.caption("Note: multi-defect rows count under each violated rule.")
    defect_df = parse_defect_breakdown(quarantine_df, scorecard_df)
    if defect_df.empty:
        st.success("Zero data quality defects detected in the quarantine table.")
    else:
        chart_col, tbl_col = st.columns([1.28, 1.0], gap="small")
        with chart_col:
            st.altair_chart(build_defect_bar_chart(defect_df), width="stretch")
        with tbl_col:
            display_defects = defect_df.copy()
            display_defects["defect_type"] = display_defects["defect_type"].astype(str).str.replace("_", " ").str.capitalize()
            st.dataframe(
                display_defects,
                width="stretch",
                hide_index=True,
                column_config={
                    "defect_type": st.column_config.TextColumn("Defect Type", width="medium"),
                    "count": st.column_config.NumberColumn("Count", format="%d", width="small"),
                    "pct_of_quarantined": st.column_config.NumberColumn("Share %", format="%.1f%%", width="small"),
                },
            )

    st.divider()

    st.markdown('<div class="section-card-title">Quarantine Records Explorer</div>', unsafe_allow_html=True)
    if quarantine_df.empty:
        st.info("No records in `quarantine_records`.")
        return

    f1, f2, f3 = st.columns([1.4, 1.2, 0.9], vertical_alignment="bottom")
    defect_options = defect_df["defect_type"].tolist() if not defect_df.empty else []
    with f1:
        selected_defects = st.multiselect(
            "Filter by defect type",
            options=defect_options,
            default=[],
            placeholder="All defect types",
            key="dq_defect_filter",
        )
    with f2:
        search_text = st.text_input(
            "Search tracking / shipment ID / reason",
            value="",
            placeholder="e.g. TRK- or HUB_BER",
            key="dq_search_text",
        )

    q_view = quarantine_df.copy()
    if selected_defects and "failure_reason" in q_view.columns:
        selected_set = set(selected_defects)
        mask = q_view["failure_reason"].apply(lambda r: bool(selected_set.intersection(split_failure_reasons(r))))
        q_view = q_view.loc[mask]

    if search_text.strip():
        needle = search_text.strip().lower()
        search_cols = [c for c in ("shipment_id", "tracking_number", "carrier_code", "hub_code", "failure_reason") if c in q_view.columns]
        if search_cols:
            match_mask = pd.Series(False, index=q_view.index)
            for col in search_cols:
                match_mask |= q_view[col].astype(str).str.lower().str.contains(needle, na=False, regex=False)
            q_view = q_view.loc[match_mask]

    with f3:
        st.download_button(
            label="Download CSV",
            data=df_to_csv_bytes(q_view),
            file_name="quarantine_records.csv",
            mime="text/csv",
            width="stretch",
            disabled=q_view.empty,
            icon=":material/download:",
        )

    max_preview = 500
    if q_view.empty:
        st.info(
            f"No quarantined rows match your search/filter (0 of {len(quarantine_df):,} total quarantined rows)."
        )
    else:
        if len(q_view) > max_preview:
            st.caption(
                f"Showing first {max_preview:,} of {len(q_view):,} matching quarantined rows — "
                f"Download CSV exports all {len(q_view):,}."
            )
        else:
            st.caption(f"Showing {len(q_view):,} of {len(q_view):,} matching quarantined rows.")
        ordered_cols = (
            ["failure_reason", *[c for c in q_view.columns if c != "failure_reason"]]
            if "failure_reason" in q_view.columns
            else list(q_view.columns)
        )
        st.dataframe(q_view[ordered_cols].head(max_preview), width="stretch", hide_index=True)


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
def main() -> None:
    st.set_page_config(
        page_title="CarrierOps Monitor — Carrier Operations KPI & Deviation Dashboard",
        page_icon="📦",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    st.markdown(PAGE_CSS, unsafe_allow_html=True)

    # Read persisted Data Source choice before rendering the collapsed expander below Export.
    path_choice_state = st.session_state.get("init_path_choice", "Default warehouse")
    custom_path_state = st.session_state.get("init_custom_db_path", str(DEFAULT_DB_PATH))
    db_path = (
        Path(custom_path_state).expanduser()
        if path_choice_state == "Custom path"
        else DEFAULT_DB_PATH
    )

    with st.sidebar:
        st.markdown(
            _html(
                f"""
                <div class="brand-lockup">
                  {_brand_logo_svg()}
                  <div class="brand-wordmark">Carrier<em>ops</em></div>
                </div>
                """
            ),
            unsafe_allow_html=True,
        )

        st.markdown('<div class="sidebar-section-label">Workspace</div>', unsafe_allow_html=True)
        nav_page = st.radio(
            "Navigation",
            options=[NAV_OVERVIEW, NAV_DEVIATIONS, NAV_ANALYTICS, NAV_QUALITY],
            index=0,
            label_visibility="collapsed",
            key="sidebar_nav_page",
        )

    def _render_data_source_expander(expanded: bool = False) -> None:
        with st.sidebar:
            with st.expander("Data Source", expanded=expanded):
                choice = st.radio(
                    "Warehouse Path",
                    options=["Default warehouse", "Custom path"],
                    index=0,
                    label_visibility="collapsed",
                    key="init_path_choice",
                )
                if choice == "Custom path":
                    st.text_input("DuckDB file path", value=str(DEFAULT_DB_PATH), key="init_custom_db_path")
                if st.button("Refresh Data", width="stretch", icon=":material/refresh:", key="init_refresh_btn"):
                    load_warehouse_data.clear()
                    st.rerun()

    if not db_path.exists():
        _render_data_source_expander(expanded=True)
        render_missing_db_state(db_path)
        st.stop()

    try:
        db_mtime_ns = db_path.stat().st_mtime_ns
        raw_tables = load_warehouse_data(str(db_path.resolve()), db_mtime_ns)
    except duckdb.IOException as exc:
        _render_data_source_expander(expanded=True)
        st.error(
            f"Unable to open DuckDB warehouse at `{db_path}` (it may be locked by a running pipeline). "
            f"Please retry in a moment.\n\nDetails: `{exc}`"
        )
        if st.button("Retry Connection", icon=":material/refresh:"):
            load_warehouse_data.clear()
            st.rerun()
        st.stop()
    except Exception as exc:  # noqa: BLE001
        _render_data_source_expander(expanded=True)
        st.error(f"Error reading DuckDB warehouse `{db_path}`: {exc}")
        st.stop()

    tables = prepare_tables(raw_tables)
    clean_df = tables[TABLE_CLEAN_SHIPMENTS]
    kpi_df = tables[TABLE_KPI_SNAPSHOTS]
    alerts_df = tables[TABLE_DEVIATION_ALERTS]
    quarantine_df = tables[TABLE_QUARANTINE_RECORDS]
    scorecard_df = tables[TABLE_DQ_SCORECARD]

    # Sidebar filters & primary Export CTA (above the fold)
    with st.sidebar:
        st.markdown('<div class="sidebar-section-label">Lane Filters</div>', unsafe_allow_html=True)

        direction_options = ["All", *DIRECTIONS]
        if not kpi_df.empty and "direction" in kpi_df.columns:
            extra = sorted(set(kpi_df["direction"].dropna().astype(str)) - set(DIRECTIONS))
            direction_options.extend(extra)
        direction = st.selectbox("Direction", options=direction_options, index=0)

        filter_source = kpi_df if not kpi_df.empty else clean_df
        carrier_options = (
            sorted(filter_source["carrier_code"].dropna().astype(str).unique().tolist())
            if not filter_source.empty and "carrier_code" in filter_source.columns
            else []
        )
        carriers = st.multiselect("Carriers", options=carrier_options, default=[], placeholder="All carriers")

        lane_options = (
            sorted(filter_source["lane"].dropna().astype(str).unique().tolist())
            if not filter_source.empty and "lane" in filter_source.columns
            else []
        )
        lanes = st.multiselect("Lanes", options=lane_options, default=[], placeholder="All lanes")

        week_range: tuple[date, date] | None = None
        if not filter_source.empty and "week_start" in filter_source.columns:
            valid_weeks = filter_source["week_start"].dropna()
            if not valid_weeks.empty:
                min_w = valid_weeks.min().date()
                max_w = valid_weeks.max().date()
                if min_w < max_w:
                    selected_range = st.date_input(
                        "Week Start Range",
                        value=(min_w, max_w),
                        min_value=min_w,
                        max_value=max_w,
                    )
                    if isinstance(selected_range, tuple) and len(selected_range) == 2:
                        week_range = (selected_range[0], selected_range[1])
                    elif isinstance(selected_range, date):
                        week_range = (selected_range, selected_range)
                else:
                    week_range = (min_w, max_w)

        st.markdown('<div class="sidebar-section-label">Export</div>', unsafe_allow_html=True)
        if DEFAULT_EXCEL_REPORT.exists():
            st.download_button(
                label="Download Excel Workbook",
                data=DEFAULT_EXCEL_REPORT.read_bytes(),
                file_name=DEFAULT_EXCEL_REPORT.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
                type="primary",
                icon=":material/download:",
            )

    # Apply global filters
    filtered_kpi_df = apply_common_filters(kpi_df, str(direction), carriers, lanes, week_range)
    filtered_clean_df = apply_common_filters(clean_df, str(direction), carriers, lanes, week_range)
    filtered_alerts_df = apply_common_filters(alerts_df, str(direction), carriers, lanes, week_range)
    weekly_df = compute_weekly_kpis(filtered_kpi_df, filtered_clean_df)

    # Canonical alert scope computed ONCE for sidebar, top bar, Hero, Terracotta, Calendar & Deviations card
    latest_week_ts = pd.Timestamp(weekly_df.iloc[-1]["week_start"]) if not weekly_df.empty else None
    scope_alerts, is_latest_week_scope = _select_latest_week_alerts(filtered_alerts_df, latest_week_ts)
    active_count = len(scope_alerts)
    crit_count = (
        int((scope_alerts["severity_norm"] == "CRITICAL").sum())
        if not scope_alerts.empty and "severity_norm" in scope_alerts.columns
        else 0
    )
    badge_cls = "sidebar-alert-dot" if active_count > 0 else "sidebar-alert-dot sidebar-alert-ok"
    sidebar_alert_label = "Active Deviations · wk" if is_latest_week_scope else "Active Deviations"

    with st.sidebar:
        st.markdown(
            _html(
                f"""
                <div class="sidebar-alert-banner" style="margin-top:0.65rem;">
                  <span style="font-size:0.76rem;font-weight:600;color:#23211D;">{_esc(sidebar_alert_label)}</span>
                  <span class="{badge_cls}">{active_count}</span>
                </div>
                """
            ),
            unsafe_allow_html=True,
        )

    # Collapsed Data Source expander below Export & live alert badge
    _render_data_source_expander(expanded=False)

    # Top micro-header bar
    otd_pill = _fmt_num(weekly_df.iloc[-1]["otd_rate_pct"], ".1f", "% OTD") if not weekly_df.empty else "— OTD"
    alert_pill_cls = "micro-pill micro-pill-alert" if crit_count > 0 else "micro-pill"
    alert_pill_text = f"{active_count} ALERTS (WK)" if is_latest_week_scope else f"{active_count} ALERTS"
    st.markdown(
        _html(
            f"""
            <div class="top-micro-bar">
              <div class="micro-crumbs">CARRIEROPS &nbsp;/&nbsp; {_esc(nav_page.upper())}</div>
              <div class="micro-pills">
                <span class="micro-pill micro-pill-dark">DB LIVE</span>
                <span class="micro-pill">{_esc(otd_pill)}</span>
                <span class="{alert_pill_cls}">{_esc(alert_pill_text)}</span>
              </div>
            </div>
            """
        ),
        unsafe_allow_html=True,
    )

    if nav_page == NAV_OVERVIEW:
        render_overview_bento(
            weekly_df,
            filtered_kpi_df,
            filtered_clean_df,
            filtered_alerts_df,
            scope_alerts,
            is_latest_week_scope,
            quarantine_df,
            scorecard_df,
            str(direction),
        )
    elif nav_page == NAV_ANALYTICS:
        render_analytics_view(weekly_df, filtered_kpi_df, filtered_clean_df)
    elif nav_page == NAV_DEVIATIONS:
        render_deviations_view(filtered_alerts_df, filtered_clean_df)
    else:
        render_quality_view(quarantine_df, scorecard_df)


if __name__ == "__main__":
    main()
