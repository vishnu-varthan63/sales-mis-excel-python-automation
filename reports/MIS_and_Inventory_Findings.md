# Automated Sales MIS & ABC Inventory Optimization Findings
**Author:** Vishnuvarthan Senthilkumar | **Dataset:** 16,640 Raw SKU Lines → **16,242 Clean Records** (80 SKUs, Nov 2025 – Oct 2026)

---

## 1. Automated Data Validation Audit
Manual weekly MIS preparation previously took **~3 hours** copying regional CSVs, fixing missing SKUs, and checking duplicate transactions by hand. Automating validation via **Power Query + Python** reduced prep time to **under 10 minutes** and quarantined **398 corrupted records**:
- Duplicate `tx_id` rows removed (`240` injected duplicates)
- Null/missing `sku_id` rows quarantined
- Negative/zero selling prices and extreme `>2.5x list_price` outliers flagged in [data_validation_anomalies.csv](../data/data_validation_anomalies.csv)

---

## 2. ABC Inventory Classification (Verified Results)

| ABC Class | SKU Count | % of SKUs | Units Sold | Annual Revenue (INR) | % of Revenue | Inventory Policy Recommendation |
| :--- | :---: | :---: | :---: | :---: | :---: | :--- |
| **A (Fast-Moving)** | 19 | 23.8% | 18,123 | ₹90.81M | **69.9%** | Tight safety stock (`1.25x` lead-time buffer) & weekly reorder review |
| **B (Moderate)** | 23 | 28.8% | 10,472 | ₹25.85M | **19.9%** | Bi-weekly automated reorder checks |
| **C (Slow-Moving)** | 38 | **47.5%** | 4,838 | ₹13.27M | **10.2%** | Reduce holding stock, bundle with Class A SKUs, or run clearance promos |

---

## 3. Seasonal Demand Spikes & Reorder Planning
- **Peak Festive Months:** `2026-10` (**₹15.07M**, `3,988` units) and `2025-11` (**₹14.93M**, `3,878` units) run ~50–65% higher than baseline off-peak months.
- **Summer Spike:** `2026-05` (**₹12.91M**, `3,353` units) requires pre-positioning Class A `Appliances` & `Electronics` 2 weeks prior based on SKU `lead_time_days` (`4–14 days`).
- Full SKU-level reorder points (`reorder_point_units`) are calculated in [abc_inventory_classification.csv](../data/abc_inventory_classification.csv) and the `ABC_Inventory_Control` sheet of [Automated_Sales_MIS.xlsx](../excel/Automated_Sales_MIS.xlsx).
