# Vietnam 3PL Logistics Performance, SLA Control Tower & Carrier Allocation Simulator

<div align="center">

![Orders](https://img.shields.io/badge/Dataset-95,999_Real_Orders-1B365D?style=for-the-badge)
![Excel](https://img.shields.io/badge/Excel-700_Live_Formulas_%26_What--If_Simulator-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Power BI](https://img.shields.io/badge/Power_BI-Executive_Control_Tower_%26_DAX-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)
![Impact](https://img.shields.io/badge/Simulated_Impact-+4.0_pp_SLA_%7C_-3,811_Late_Orders-0D9488?style=for-the-badge)

</div>

An end-to-end **Supply Chain & Logistics Analytics** project evaluating **95,999 real Vietnam e-commerce / 3PL orders** across **5 shipping carriers**, **6 route corridors**, and **704 district-level locations**. Built with **Microsoft Excel** (data audit, live formula modeling, What-If carrier re-allocation simulator) and **Power BI Desktop** (corporate executive Control Tower with DAX & AI Decomposition Tree).

---

## 1. Business Problem & Objective

In Vietnam's multi-carrier 3PL network, logistics managers must balance **Delivery On-Time SLA**, **transit speed (Leadtime)**, and **Cost-to-Serve (VND/order)** across vastly different urban and provincial corridors.

Across the 6-week baseline dataset (**95,999 orders**, `2020-07-28` to `2020-09-08`):
- **Pickup On-Time** reached **90.3%** (strong first-mile execution).
- **Delivery On-Time** lagged at **84.8%**, resulting in **14,492 late deliveries** and elevated customer service risk.
- **Total Estimated Freight Spend:** **174.16M VND** (**1,814 VND/order** average).

**Goal:** Audit raw operational data, isolate root-cause bottlenecks by **Route × Carrier × Urban/Rural**, visualize performance in an executive **Power BI Control Tower**, and design a **cost-neutral Carrier Re-Allocation Strategy** in **Excel**.

---

## 2. Forensic Data Quality Audit (Before Modeling)

All **95,999 rows** were audited prior to modeling, uncovering **4 real-world data & operational constraints** embedded directly into the Excel & Power BI logic:
1. **Data Integrity (99.99% Clean):** `0` duplicate `order_id`s, `0` negative leadtimes, `0` zero/negative weights or fees. Flagged **1 order** missing `sla_return` and **11 orders** with `return_initiated` without a closed `returned` timestamp.
2. **Carrier Network Coverage Constraint:** **Shipping Carrier D** operates exclusively on **2 routes** (`Intra city` and `Special same region`), whereas Carriers A, B, C, and E serve all **6 national routes**. The allocation simulator enforces a `0%` cap on non-serviced routes.
3. **Return Tracking Scope Caveat:** All **885 `DELIVERY FAILED` / returned orders** are recorded exclusively on **Carriers A (788)** and **D (97)**; Carriers B, C, and E show `0` return logs in the source data. Return SLA benchmarking is therefore strictly scoped to A & D to avoid selection bias.
4. **Pickup Evaluation Scope:** **11,936 orders (12.4%)** are `dropoff` shipments (no carrier pickup); Pickup On-Time % is evaluated strictly on the **84,063 `pickup` orders**.

---

## 3. Part 1 — Excel Control Tower & What-If Simulator (`Vietnam_3PL_Control_Tower_Model.xlsx`)

A 4-sheet corporate Excel model containing **700 live Excel formulas** (`SUM`, `SUMIF`, `IFERROR`, `IF` — zero hardcoded outputs) with blue-text inputs, green cross-sheet links, and yellow editable scenario levers:

| Sheet | Purpose & Key Logic |
| :--- | :--- |
| **`01_Executive_Summary`** | Network-wide KPI cards, 5-Carrier Scorecard, 6-Route Corridor Summary, native Carrier SLA Bar Chart, and Forensic Data Audit Notes. |
| **`02_Carrier_Route_Matrix`** | Single source of truth across all **26 serviceable Route × Carrier pairs** (Orders, Delivered, On-Time/Late counts, Avg Fee, Cost/kg, Avg Leadtime, Avg Delay When Late). |
| **`03_Urban_Rural_Returns`** | Origin–Destination Urban vs. Rural performance matrix (`Urban→Urban`, `Urban→Rural`, `Rural→Urban`, `Rural→Rural`) + Reverse Logistics SLA audit highlighting **Carrier D's critical 14.5% Intra-city Return On-Time**. |
| **`04_Allocation_Simulator`** | Interactive **What-If Carrier Re-Allocation Simulator** with built-in `100%` route integrity checks and multi-carrier risk diversification caps (`≤ 55–60%` per carrier per route). |

### Verified What-If Simulation Results (Excel Model)
| Metric | Baseline (Actual) | Target Re-Allocation | Net Impact |
| :--- | :---: | :---: | :---: |
| **Network Delivery On-Time %** | **84.8%** | **88.8%** | **+4.0 percentage points** |
| **Estimated Late Deliveries (6 weeks)** | **14,492** | **10,681** | **-3,811 late orders** *(~33,000+/yr)* |
| **Total Est. Shipping Spend (VND)** | **174,164,901** | **174,417,117** | **+0.14%** *(Virtually Cost-Neutral)* |

---

## 4. Part 2 — Power BI Executive Control Tower (`Vietnam_3PL_Control_Tower_Executive.pbix`)

Designed around the **3-Tier Executive "Z-Pattern" Layout** on a clean **Corporate Office Theme** (`#F4F6F9` canvas, white rounded cards `#FFFFFF`, Navy `#1B365D` / Teal `#0D9488` / Alert Red `#DC2626` palette):

- **Header & Controls:** Executive title banner + interactive **Route Corridor Dropdown Slicer** (`raw_data[route]`).
- **Tier 1 — Executive Health (5 KPI Cards):** `Total Orders (95,999)` · `Delivery On-Time % (84.8%)` · `Pickup On-Time % (90.3%)` · `Late Deliveries (14,492)` · `Avg Shipping Fee (1,814 VND)`.
- **Tier 2 — Bottleneck Identification (2 Core Visuals):**
  - *Clustered Bar Chart:* Delivery On-Time % ranking across all 5 carriers.
  - *Line & Clustered Column Combo Chart:* Order Volume (columns) vs. Delivery On-Time % (line) by Route — immediately exposing **Intra-city (54.2% volume, lowest SLA)**.
- **Tier 3 — Root-Cause & Actionable Decision Matrix:**
  - *AI Decomposition Tree:* Drills down `Late Deliveries (14,492)` across `route → 3pl_name → buyer_in_urban_rural`, isolating **`Intra city → Shipping Carrier C`** as the #1 network bottleneck.
  - *Route × 3PL Matrix:* Cross-tabulated Delivery On-Time % table for carrier re-allocation decisions.

### Core DAX Measures Implemented
- `Total Orders = COUNT('raw_data'[order_id])`
- `Delivery On-Time % = VAR OnTime = CALCULATE(COUNTROWS('raw_data'), 'raw_data'[check_delivery_ontime] = "Ontime") VAR Late = CALCULATE(COUNTROWS('raw_data'), 'raw_data'[check_delivery_ontime] = "Late") RETURN DIVIDE(OnTime, OnTime + Late, 0)`
- `Pickup On-Time %` *(excluding `dropoff` orders)* · `Late Deliveries` · `Avg Shipping Fee` · `Avg Delivery Leadtime (hrs)`

---

## 5. Key Analytical Findings — Route Champions Matrix

No single carrier wins across all corridors. Optimal 3PL procurement requires **route-specific allocation**:

| Route Corridor | Volume (Share) | Best SLA Carrier | Weakest SLA Carrier | Strategic Insight |
| :--- | :---: | :--- | :--- | :--- |
| **Intra city** | 52,014 (54.2%) | **Carrier B (88.3%, 22.0h)** | Carrier D (73.6%) & C (74.0%) | Shifting volume from C → B gains **+14.3 pp** SLA for only **+8 VND/order** |
| **Intra region** | 20,824 (21.7%) | **Carrier A (96.9%, 27.5h)** | Carrier E (87.6%, 40.1h) | Carrier A is both **cheapest (1,805 VND)** and **fastest** |
| **Cross region** | 10,455 (10.9%) | **Carrier A (91.7%, 53.0h)** | Carrier E (69.9%, 85.0h) | Carrier A outperforms E by **+21.8 pp** and **32 hours** |
| **Special same region** | 7,273 (7.6%) | **Carrier D (95.6%, 22.5h)** | Carrier E (37.6%, 92.3h) | Carrier D is **2x–4x faster** than all competitors |
| **Intra region tỉnh** | 3,464 (3.6%) | **Carrier A (95.4%, 31.6h)** | Carrier B (85.5%, 49.8h) | Carrier A leads by **+10.0 pp** |
| **Cross region tỉnh** | 1,969 (2.1%) | **Carrier C (90.6%, 73.6h)** | Carrier B (71.8%, 90.0h) | Carrier C leads SLA at near-lowest cost (**1,793 VND**) |

> **Reverse Logistics Red Flag:** Although **Carrier D** dominates forward delivery on `Special same region` (**95.6%**), its **Intra-city Return On-Time is critically low at 14.5% (12/83 on-time)** — warranting immediate SLA governance.

---

## 6. Repository Files & How to Use

- **`Vietnam_3PL_Control_Tower_Executive.pbix`** — Open in **Power BI Desktop** to interact with the Control Tower, Route Slicer, and AI Decomposition Tree.
- **`Vietnam_3PL_Control_Tower_Model.xlsx`** — Open in **Microsoft Excel** and adjust the yellow Target Share % cells on `04_Allocation_Simulator` to test custom 3PL allocation scenarios live.
- **`CASE_STUDY.md`** — Full consulting case study write-up and 3-minute executive summary.

---

## Author
**Ha Nguyen Tuan Hung** — Logistics & Supply Chain Management (UTH, GPA 3.71/4.00) · Dual FIATA Diploma Candidate (FD & FHD)  
📧 `hanguyentuanhung1606@gmail.com` · 🔗 [LinkedIn](https://www.linkedin.com/in/nguyễn-tuấn-hùng-hà-187a513a8)
