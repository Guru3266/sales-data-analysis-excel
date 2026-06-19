# Sales Data Analysis using Microsoft Excel

End-to-end sales analysis of a 450-order FY2024 dataset, built entirely in Excel using PivotTable-style formulas, VLOOKUP, charts, and conditional formatting — packaged as a single interactive workbook with a live dashboard.

## 📂 File

| File | Description |
|---|---|
| `Sales_Data_Analysis.xlsx` | Full workbook (Dashboard, Raw Data, Pivot Summary, VLOOKUP Analysis, Lookup Tables) |

> Dataset is synthetic, generated for portfolio purposes — 450 orders across 4 regions, 4 categories, and 14 products over FY2024.

## 🛠 Skills Demonstrated

- **VLOOKUP** — Margin % and Profit pulled into `Raw Data` from a lookup table; Region Manager & Monthly Target pulled into a dedicated `VLOOKUP Analysis` sheet
- **PivotTable-style summaries** — Sales/Profit by Category, by Region, by Month, and a formula-ranked Top 10 Products table, all built with `SUMIFS`, `SUMPRODUCT`, `LARGE`, and `INDEX/MATCH` so they recalculate automatically when the data changes
- **Charts** — Bar (Top Products, Sales by Region), Line (Monthly Trend), Pie (Sales Share by Category)
- **Conditional Formatting** — Data bars on Sales, 3-color scale on Profit, highlight rule on low-efficiency orders, icon set + color scale on the dashboard's region snapshot

## 📊 Workbook Structure

1. **Dashboard** — KPI cards (Total Sales, Total Profit, Total Orders, Avg Order Value, Profit Margin) + 4 charts + region snapshot table
2. **Raw Data** — 450 transaction-level rows as a native Excel Table (`SalesData`), ready for inserting your own native PivotTable via `Insert → PivotTable`
3. **Pivot Summary** — Category, Region, and Monthly breakdowns, plus the Top 10 Products ranking
4. **VLOOKUP Analysis** — Per-order Region Manager and Target lookup with % of Target
5. **Lookup Tables** — Category Margin table and Region Manager table referenced by the VLOOKUP formulas

## 📈 Key Insights (FY2024)

- **Total Sales:** ~$275K across 450 orders | **Overall Profit Margin:** ~22.6%
- **Top category:** Furniture (45% of sales), led by *Standing Desk* and *Ergonomic Office Chair*
- **Strongest region:** East, ~10% above the regional average
- **Seasonality:** Sales dip in spring (Apr–May) and rebound sharply going into July

## 🖼 Dashboard Preview

![Dashboard preview](dashboard_preview.png)

## ✅ How to Use

1. Download `Sales_Data_Analysis.xlsx` and open in Excel (or LibreOffice Calc)
2. All values are formula-driven — try changing a few rows in `Raw Data` and watch the `Dashboard` and `Pivot Summary` update automatically
3. To add a native interactive PivotTable: select any cell inside the `SalesData` table on the `Raw Data` sheet → `Insert → PivotTable`

## 🧰 Tools

Microsoft Excel (formulas, Excel Tables, charts, conditional formatting)
