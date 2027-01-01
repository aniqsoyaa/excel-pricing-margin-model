# Superstore Retail: Pricing, Margin & Scenario Model (Excel)

**Tools:** Microsoft Excel (Dynamic Formulas, `SUMIFS`/`COUNTIFS`/`AVERAGEIFS`, `INDEX/MATCH`, Data Validation Dropdowns, Conditional Formatting, Embedded Charts, Power Query M-Code) · Python (`openpyxl` build script)  
**Deliverable:** [Superstore_Pricing_Margin_Scenario_Model.xlsx](Superstore_Pricing_Margin_Scenario_Model.xlsx) *(6 tabs · 9,993 clean order lines · **0 formula errors** verified in Excel)*

---

## Visual Preview

![Superstore Discount Leakage & Scenario Impact](docs/images/excel_pricing_summary.png)

---

## 1. Executive Summary & Business Problem

Over FY2015–FY2018, Superstore generated **$2.30M** in sales across 9,993 order lines, yet net profit margin averaged only **12.47% ($286,409)**.

This interactive Excel financial model isolates **where margin is leaking**, documents raw data cleaning (**10,800 → 9,993 rows**), and gives leadership a **1-click Scenario Control Panel** to stress-test discount caps, price increases, cost inflation, and customer churn assumptions.

### Verified Baseline vs. Recommended Policy

| Metric | Base Case (Actual) | 20% Discount Cap *(10% Churn)* | Change |
|---|---:|---:|---:|
| **Total Revenue** | $2,296,919 | $2,457,906 | **+7.0%** |
| **Gross Profit** | $286,409 | **$497,181** | **+$210,772 (+73.6%)** |
| **Profit Margin %** | 12.47% | **20.23%** | **+776 bps** |
| **Avg Discount %** | 15.6% | 12.7% | -290 bps |

---

## 2. Key Analytical Findings

### Finding 1: Deep discounts (>20%) wipe out 42% of all full-price profits
* **0% Discount (Full Price — 4,798 lines):** $1.09M sales → **+$320,988 profit (29.5% margin)**
* **1%–20% Discount (3,803 lines):** $846.5K sales → **+$100,785 profit (11.9% margin)**
* **21%+ Discount (only 1,392 lines — 13.9% of orders!):** $362.5K sales → **-$135,364 LOSS (-37.3% margin)**

### Finding 2: Three sub-categories lose money every year
* **Tables:** **-$17,725 loss** (-8.6% margin · 26.1% avg discount)
* **Bookcases:** **-$3,473 loss** (-3.0% margin · 21.1% avg discount)
* **Supplies:** **-$1,189 loss** (-2.6% margin · **7.7% avg discount** — indicates a COGS/vendor cost problem, not just discounting)

### Finding 3: Thin buffer against cost inflation
* Under a **+5% COGS inflation stress test** with no pricing action, profit drops **-$100,526 (-35.1%)** from $286.4K to **$185.9K** (8.09% margin).

---

## 3. Workbook Architecture (6 Tabs)

1. **`Executive_Dashboard`** — Interactive **Scenario Dropdown** (`Base Case`, `20% Discount Cap (Rec.)`, `15% Cap + 2% Price Lift`, `COGS Stress (+5% Cost)`, `Custom Inputs`), 5 live KPI cards, Category Base vs. Scenario table, and **3 embedded Excel charts**.
2. **`Scenario_Model`** — Assumptions Library (financial-model blue input cells), full 5-scenario comparison table, **2-Way Sensitivity Matrix** *(Max Discount Cap % × Capped-Order Retention %)* with color-scale conditional formatting, Regional summary, and Category × Year breakdown.
3. **`Discount_Analysis`** — Discount Band economics table, all **17 sub-categories ranked by profit** with automated action flags (`Cap Discount Immediately` / `Review Pricing / Costs` / `Protect & Scale`), and a horizontal Margin % bar chart.
4. **`Clean_Data`** — All **9,993 clean transactional rows** with live formula columns (`List Price`, `Implied COGS`, `Profit Margin %`, `Discount Band`, `Effective Discount`, `Volume Factor`, `Scenario Sales`, `Scenario COGS`, `Scenario Profit`) that recalculate dynamically whenever you change the dropdown on `Executive_Dashboard`.
5. **`Raw_Data_Audit`** — Documents removing **806 malformed trailing summary rows** and **1 exact duplicate** from the raw 10,800-row export, plus a reusable **Power Query M-code script**.
6. **`Executive_Memo`** — 1-page VP-ready memo summarizing business problem, findings, quantified recommendations, and analytical caveats.

---

## 4. How to Explore & Reproduce

1. Open **[Superstore_Pricing_Margin_Scenario_Model.xlsx](Superstore_Pricing_Margin_Scenario_Model.xlsx)** in Microsoft Excel.
2. On **`Executive_Dashboard`**, click the yellow dropdown cell **`C6`** to toggle between scenarios — watch all **9,993 rows**, **5 KPI cards**, and **charts** update live!
3. To test your own policy, edit the blue cells in **`Scenario_Model` row 10** (`Custom Inputs`) and select `Custom Inputs` in the dashboard dropdown.
4. To regenerate from scratch:
   ```bash
   python scripts/build_excel_model.py
   ```

---

## 5. Ready-to-Use Resume Bullet Points

> **Superstore Pricing, Margin & Scenario Model** *(Microsoft Excel, Power Query)*
> * Audited and cleaned a **10,800-row retail dataset** down to **9,993 valid order lines** (removing 806 malformed summary rows and duplicates) and documented a reusable **Power Query (M-code)** ingestion pipeline.
> * Identified **$135.4K in margin leakage** from just 13.9% of orders discounted above 20% — wiping out **42% of full-price profits** — and flagged 3 loss-making sub-categories led by Tables (-$17.7K).
> * Built an interactive **6-tab Excel decision model** with `SUMIFS`/`INDEX-MATCH`, data-validation scenario toggles, a **2-way sensitivity matrix** (Discount Cap × Order Retention), and 3 live charts quantifying a **+$210.8K (+73.6%) profit lift** from a 20% discount cap assuming 10% churn.
