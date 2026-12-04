# Automated Mobility Fleet MIS & Executive Analytics Dashboard

An end-to-end Management Information System (MIS) and Business Intelligence solution designed for Indian corporate mobility operations. This project automates daily fleet performance reporting in **Excel (VBA/Macros)** and delivers interactive executive and exception-tracking insights in **Power BI (DAX)**.

---

## Business Problem
Corporate fleet and mobility operators manage thousands of daily vehicle logs across multiple cities, vehicle categories, and client segments. Manual MIS reporting often leads to:
* Delayed branch-level P&L visibility and repetitive copy-paste formatting.
* Unnoticed data entry anomalies (e.g., missing odometer readings or negative fuel entries) distorting unit economics.
* Difficulty identifying high-downtime or high-maintenance outlier vehicles eroding fleet margins.

## Key Metrics (6-Month Fleet Snapshot)
* **Total Records Processed:** 10,980 daily vehicle logs (4 Branches: Delhi NCR, Mumbai, Bengaluru, Pune)
* **Total Revenue:** ₹37.30M
* **Total Operating Cost:** ₹31.32M
* **Net Operating Margin:** 16.03%
* **Fleet Utilization Rate:** 78.44%
* **Total Fleet Downtime:** 12,434.4 Hours

---

## Solution Architecture

### Phase 1: Automated Excel MIS Tracker (`mobility_fleet_raw_data.xlsm`)
* **Structured Data Model (`Raw_Data`):** Converted raw operational logs into a dynamic Excel Table (`tblFleet`) with automated helper columns for standardized `Month` grouping and sanitized `Total_Cost_INR` calculations.
* **Automated Data Quality Audit (`Data_Quality_Check`):** Formula-driven validation panel that automatically flags missing `Distance_KM` entries (25 blanks) and negative `Fuel_Cost_INR` anomalies (25 records), outputting a dynamic `PASS / FLAGGED` health status.
* **Interactive MIS Summary (`Mis_Summary`):** Dual Pivot Tables (Branch Financial Summary & Vehicle Type Status Mix) linked via synchronized `Month` and `Client_Segment` slicers.
* **1-Click VBA Automation (`Refresh_MIS`):** Custom macro wired to a dashboard button that refreshes all Pivot caches, stamps an audit-ready refresh timestamp, and exports a standardized, date-stamped PDF report (`Mobility_MIS_Report_Sample.pdf`).

### Phase 2: Power BI Executive & Exception Dashboard (`Fleet_dashboard.pbix`)
Built 8 custom **DAX measures** (`Total Revenue`, `Total Cost`, `Net Margin %`, `Fleet Utilization %`, `Idle Rate %`, `Revenue per KM`, `Cost per KM`, `Total Downtime Hrs`) powering a 2-page interactive report:

1. **Page 1 — Executive Overview:**
   * Headline KPI cards for Revenue, Cost, Margin %, Utilization %, and Downtime.
   * Monthly Revenue vs. Cost trend line, Branch-level P&L comparison, and Vehicle Type utilization breakdown with interactive `Branch` and `Client_Segment` slicers.
2. **Page 2 — Fleet Exceptions Tracker:**
   * **Maintenance Outlier Scatter Plot:** Maps `Distance_KM` vs. `Maintenance_Cost_INR` by vehicle type to flag cost-heavy assets.
   * **Unit Economics Comparison:** Benchmarks `Revenue per KM` against `Cost per KM` across `EV Sedan`, `Sedan`, `SUV`, and `Tempo Traveller`.
   * **Top 10 High-Downtime Vehicles Table:** Dynamically isolates the worst-performing vehicles by downtime hours alongside their `Cost per KM` and `Net Margin %`.

---

## Dashboard Previews

### 1. Executive Overview
![Executive Overview](executive_overview.png)

### 2. Fleet Exceptions Tracker
![Fleet Exceptions](fleet_exceptions.png)

---

## Repository Structure
```text
├── mobility_fleet_raw_data.xlsm       # Automated Excel MIS with Pivot Tables, Audit Tab & VBA Macro
├── Fleet_dashboard.pbix               # 2-Page Power BI Dashboard with DAX Measures
├── Mobility_MIS_Report_Sample.pdf     # Sample 1-click PDF output generated via VBA
├── executive_overview.png             # Power BI Page 1 screenshot
├── fleet_exceptions.png               # Power BI Page 2 screenshot
└── README.md
