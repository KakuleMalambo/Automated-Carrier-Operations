# Weekly Carrier Operations KPI & Deviation Digest

**Reporting Week:** 2026-12-21 | **Prior Week:** 2026-12-14 | **Active Alerts:** 9 (7 Critical)

## Executive KPI Snapshot

| KPI | Current Week | WoW Delta |
| --- | ---: | ---: |
| Total Shipments | 1,965 | — |
| Delivered | 1,870 | — |
| OTD Rate | 94.2% | -0.41 pp |
| First-Attempt Success | 91.1% | — |
| Avg Transit Days | 2.74 d | +0.03 d |
| P95 Transit Days | 4.66 d | — |
| Avg Injection Lag | 8.22 h | +0.03 h |
| Delayed | 96 | — |
| Lost Claims | 32 | — |

## Top 3 Deviations Requiring Immediate Follow-Up

1. 🔴 **CRITICAL** — **DHL_EU** | DE->CH (Inbound Return)
   - **OTD Rate:** **0.00%** vs 79.38% (Δ -79.38 pp)
   - **Owner:** Claims & Resolution
   - **Action:** Open claims review with DHL_EU on DE->CH (inbound_return): OTD is 0.00% vs 79.38% baseline.

2. 🔴 **CRITICAL** — **GLS_EURO** | DE->IT (Outbound)
   - **OTD Rate:** **0.00%** vs 79.35% (Δ -79.35 pp)
   - **Owner:** Carrier Escalation
   - **Action:** Escalate SLA breach to GLS_EURO on DE->IT (outbound): OTD is 0.00% vs 79.35% baseline.

3. 🔴 **CRITICAL** — **SWISS_POST** | DE->CH (Inbound Return)
   - **OTD Rate:** **0.00%** vs 76.14% (Δ -76.14 pp)
   - **Owner:** Carrier Escalation
   - **Action:** Escalate SLA breach to SWISS_POST on DE->CH (inbound_return): OTD is 0.00% vs 76.14% baseline.

*Showing top 3 of 9 active deviations. See the Excel workbook for the complete alert register.*

## Data Quality Scorecard

| Metric | Value |
| --- | ---: |
| Total Raw Rows | 24,000 |
| Clean Rows | 23,400 |
| Quarantined Rows | 600 |
| Completeness % | 99.50% |
| Validity % | 98.50% |
| Uniqueness % | 99.50% |

**Top Defect Types:**
- `duplicate_tracking`: 120
- `invalid_weight`: 120
- `missing_carrier_code`: 120
- `timestamp_inversion`: 120
- `unknown_country_code`: 120
