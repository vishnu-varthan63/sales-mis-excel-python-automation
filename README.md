# Automated Sales MIS & Inventory Forecasting Pipeline (Excel & Python)

**Role:** Data / Business Analyst | **Tech Stack:** Excel (Power Query, `SUMIFS`/`COUNTIF`, `XLOOKUP` model, Pivot-ready), Python (`Pandas`, `NumPy`, `Matplotlib`), Automated Data Validation & ABC Inventory Analytics

> *Note: Dataset (`16,640` raw SKU-level rows across 80 SKUs) is synthetically generated with realistic data quality anomalies for portfolio demonstration.*

---

## 1. Business Problem & Automation Impact
Weekly sales MIS compilation previously required **3 hours** of manual spreadsheet merging, VLOOKUP/XLOOKUP fixes, and manual anomaly checks across regional files. This project automates end-to-end ingestion, data validation, Excel MIS generation, and ABC inventory classification—cutting preparation time from **3 hours to under 10 minutes**.

### Verified Results
- **Data Quality Automation:** Audited **16,640 raw SKU records**, quarantining **398 invalid rows** (duplicate IDs, missing SKUs, negative prices, and `>2.5x` outliers) into a separate audit sheet, leaving **16,242 clean rows**.
- **ABC Inventory Pareto:** **19 Class A SKUs (`23.8%`)** generate **69.9% (`₹90.81M`)** of revenue, while **38 Class C SKUs (`47.5%`)** account for only **10.2% (`₹13.27M`)**—highlighting working capital tied up in slow-moving stock.
- **Seasonal Spikes:** Identified peak demand surges in **Oct 2026 (`₹15.07M`)**, **Nov 2025 (`₹14.93M`)**, and **May 2026 (`₹12.91M`)** with SKU-specific reorder points.

---

## 2. Visual Analytics

### ABC Inventory Pareto (80 SKUs)
![ABC Inventory Pareto](./charts/01_abc_inventory_pareto.png)

### Monthly Seasonal Demand & Regional Sales MIS
![Seasonal Demand and Regions](./charts/02_seasonal_demand_and_regions.png)

---

## 3. Repository Structure

| Component | Description | Link |
| :--- | :--- | :--- |
| **Automation Script** | Python pipeline: data validation, EDA, ABC classification, Excel builder | [run_mis_and_inventory_eda.py](./scripts/run_mis_and_inventory_eda.py) |
| **Excel MIS Workbook** | 5-sheet `.xlsx` with live `SUMIF`/`COUNTIF` formulas, audit & ABC tabs | [Automated_Sales_MIS.xlsx](./excel/Automated_Sales_MIS.xlsx) |
| **Power Query M Script** | Reusable Power Query ingestion & validation transformation script | [power_query_m_steps.pq](./excel/power_query_m_steps.pq) |
| **Findings Report** | Validation summary, ABC policy recommendations, seasonal peaks | [MIS_and_Inventory_Findings.md](./reports/MIS_and_Inventory_Findings.md) |
| **Clean & Audit Datasets** | Raw/clean MIS CSVs, quarantined anomalies, and ABC reorder table | [data/](./data/) |
