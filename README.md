# L1 Service Desk – SLA & TAT MIS Tracker (Excel)

An automated **L1 IT Service Desk & MIS Reporting Workbook** built in Microsoft Excel to log multi-channel support tickets, calculate Turnaround Time (TAT), track Service Level Agreement (SLA) compliance, and monitor First Contact Resolution (FCR) performance.

![MIS Scorecard Preview](dashboard_preview.png)
*(Replace `dashboard_preview.png` with the filename of your uploaded dashboard screenshot)*

---

## Business Objective
B2B Service Desk operations require strict adherence to Statement of Work (SoW) scorecards, minimal escalations, and accurate resolution logs. This tracker eliminates manual SLA calculations by automating TAT tracking and providing an interactive, single-page MIS Scorecard for daily operational reviews.

---

## Key Metrics Tracked (KPIs)
* **Total Tickets:** 30 logged incidents across Call, Email, Chat, and Portal channels.
* **SLA Compliance %:** 67% of resolved tickets met their priority-tier SLA target.
* **FCR Rate % (First Contact Resolution):** 70% of resolved tickets closed at L1 without escalation.
* **Escalation Rate %:** 30% of tickets escalated to L2/L3 support.
* **Average TAT (Hrs):** 5.78 hours average turnaround time across resolved tickets.

---

## Workbook Architecture (4 Sheets)

| Sheet Name | Purpose | Key Features |
|---|---|---|
| `SLA_Reference` | Dynamic SLA lookup matrix (`SLA_Matrix`) | Defines target resolution hours by priority: **P1 – Critical (2 hrs)**, **P2 – High (4 hrs)**, **P3 – Medium (8 hrs)**, **P4 – Low (24 hrs)**. |
| `Raw_Ticket_Log` | Central ticket & resolution log (`TicketLog`) | 9 raw input columns + 4 automated calculated columns (`TAT_Hours`, `Target_SLA_Hrs`, `SLA_Status`, `FCR_Flag`) handling open, pending, and resolved tickets. |
| `Pivot_Helper` | Aggregation engine | Houses 4 structured Pivot Tables powering the dashboard visuals. |
| `MIS_Scorecard` | Executive dashboard | 5 live KPI cards, 4 interactive Pivot Charts, and 2 cross-linked Slicers (`Channel` and `Priority`). |

---

## Excel Formulas & Technical Highlights
* **Dynamic SLA Lookups:** Uses `XLOOKUP` against `SLA_Matrix` so SLA targets can be updated centrally without editing row formulas.
* **Automated TAT & Breach Flagging:** Uses `IF`, `AND`, and `ROUND` to compute decimal turnaround hours and automatically classify tickets as **Met**, **Breached**, or **In Progress**.
* **Interactive Filtering:** Slicers for **Channel** and **Priority** are linked to all 4 Pivot Charts via **Report Connections** for instant drill-downs.
* **Dashboard Visuals:**
  1. **SLA Adherence by Priority (%)** – 100% Stacked Bar Chart
  2. **Agent Performance (Tickets & Avg TAT)** – Clustered Column Chart
  3. **Ticket Volume by Channel** – Doughnut Chart
  4. **Escalations by Issue Category** – Clustered Bar Chart

---

## How to Use
1. Download `Service_Desk_SLA_MIS_Tracker.xlsx`.
2. Add new incident rows directly to the bottom of the `TicketLog` table on the `Raw_Ticket_Log` sheet—all formulas auto-fill automatically.
3. Go to **Data → Refresh All** to update all Pivot Tables, KPI cards, and charts on `MIS_Scorecard`.

---

## Author
**Anushka Sahu**  
*Tools Used:* Microsoft Excel (Tables, XLOOKUP, Pivot Tables, Pivot Charts, Slicers)
