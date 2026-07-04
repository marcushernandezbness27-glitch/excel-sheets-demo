# Case Study: Excel Sales Performance Workbook

## Context

A stainless steel fabrication company tracks 150+ orders per year across 5 regions and 8 product lines. Sales data lives in a CSV export from their order management system. The owner wants a self-refreshing Excel workbook that shows revenue by region, product margin, monthly trends, and rep performance — without needing a BI tool.

## What Was Built

A single Excel workbook with 4 sheets:

1. **Power Query data layer** — imports the CSV, enforces data types, and calculates Revenue, Gross Profit, and Margin % as columns (not hardcoded values — recalculates on refresh)
2. **Pivot Tables sheet** — 4 pivots covering the key business questions
3. **Dashboard sheet** — 4 charts arranged in a 2×2 grid with a KPI summary row at the top

## Design Decisions

**Power Query instead of formulas for calculated columns**  
Revenue and margin are calculated in the query, not as worksheet formulas. This means they recalculate automatically when the source CSV is updated and refreshed — no dragging formulas down a new column each month.

**Line chart for monthly revenue, bar for everything else**  
Monthly trend is a time series — line chart makes the direction readable at a glance. Region, product, and rep comparisons are categorical — clustered bar lets you rank quickly without needing to read the axis.

**INDEX/MATCH for Top Region KPI**  
`=INDEX(region, MATCH(MAX(SUMIF(...)), SUMIF(...), 0))` — surfaces the top-revenue region dynamically. If the data changes, the KPI updates without touching the formula. A simpler approach (just reading from the pivot) would break if the pivot sort order changed.

**Conditional formatting matched to intent**  
- Data bars on region revenue: shows relative size without needing to read numbers  
- Color scale on gross profit: immediately flags low-margin products  
- Top-1 highlight on margin %: identifies the highest-margin rep at a glance

## Honest Gaps

- No VBA or macros — refresh is manual (Data → Refresh All). An automated refresh would require either VBA or a scheduled task.
- Dataset is synthetic — real-world data would have nulls, duplicates, and inconsistent product naming that Power Query steps would need to handle.
- No slicers or report filters on the dashboard — adding a Region slicer connected to all 4 charts is the natural next step for an interactive version.
