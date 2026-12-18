# Padauk Mart 2025 Sales Dashboard

An interactive Excel dashboard built from four months of raw branch sales exports. It turns messy files into one clean dataset and answers practical questions about sales, products, branches, staff and payment habits.

![Dashboard preview](/Excel_Projects_Data_Analytics/Images/Picture1.png)

![Dashboard preview](/Excel_Projects_Data_Analytics/Images/Picture2.png)
---

## Project Overview

Padauk Mart is a retail chain with 5 branches across Myanmar. Sales data arrived as separate monthly files with report headers, blank rows, duplicates, inconsistent names and a combined "Branch - Staff" column.

I cleaned and combined the data with **Power Query**, analysed it with **PivotTables**, and built a one-page **dashboard** with KPI cards, 10 charts and 5 slicers. Each chart has a short, plain-language insight underneath it.

| | |
|---|---|
| **Period** | 1 Jan to 30 Apr 2025 |
| **Currency** | MMK (Myanmar Kyat) |
| **Scope** | 5 branches, 10 staff, 10 products, 4 categories |
| **Size** | 1,191 sale lines, 659 unique invoices, 3,871 units sold |
| **Total sales** | 35.95M MMK |

---

## Business Questions

1. How do sales and transaction volumes change month to month?
2. Which branches contribute the most, and how does each branch trend over time?
3. Which days of the week generate the highest average sale?
4. Which products and categories drive revenue?
5. Who are the top-performing staff members?
6. How do customers prefer to pay, and is that changing?

---

## Tools & Technologies

| Tool | Why I used it |
|---|---|
| **Excel Power Query** | Combine four monthly files and clean them with repeatable steps, so new data can be added with one refresh |
| **Excel Tables** | Keep the cleaned data dynamic and easy to reference |
| **PivotTables (21)** | Summarise sales by month, branch, product, category, staff, weekday and payment method |
| **PivotCharts (10)** | Turn each summary into a chart that updates with the data |
| **Slicers (5)** | Let viewers filter the whole dashboard by Branch, Month, Product, Category and Staff |
| **Excel formulas** | `XLOOKUP` for the top branch KPI, `INDEX/MATCH` for "Staff - Branch" chart labels |

---

## Dataset

**Source:** Four monthly branch sales exports (January to April 2025) and one product lookup table, loaded with Power Query.

### Final `Sales` table (1,191 rows, 14 columns)

| Column | Description |
|---|---|
| Sale Date | Date of sale |
| Invoice | Invoice number (e.g. `INV-00001`) |
| Line | Line number |
| Branch | Branch name (5 branches) |
| Staff | Salesperson (10 staff) |
| Product ID | `P01` to `P10` |
| Qty | Units sold |
| Unit Price | Price per unit (MMK) |
| Payment | Cash, Mobile Pay or Card |
| Product | Product name (added from the product lookup) |
| Category | Drinks, Food, Household or Personal Care (added from the product lookup) |
| Sales | `Qty x Unit Price` (calculated) |
| Day name | Day of the week (calculated) |
| Month name | Month (calculated) |

---

## Project Structure

```
.
├── README.md
├── dashboard_datalab.xlsx        # Sales data, pivot tables and dashboard
└── images/
    └── dashboard.png             # Dashboard screenshot
```

Inside `dashboard_datalab.xlsx`:

| Sheet | Contents |
|---|---|
| `Sales` | Clean data table loaded from Power Query |
| `Pivot Tables` | 21 PivotTables and helper formulas |
| `Dashboard` | KPI cards, 10 charts with insights, 5 slicers |

---

## Data Preparation and Cleaning

All steps were done in Power Query so they can be repeated on new data.

| Step | Why |
|---|---|
| Combined the four monthly files | One dataset is needed for trend analysis |
| Removed report header rows, blank rows and a notes column | They are not sales records and would distort totals |
| Removed duplicate rows | Prevents double-counted sales |
| Promoted headers and set data types (dates, whole numbers) | Needed for correct sorting, grouping and maths |
| Split `Branch - Staff` into two columns and trimmed spaces | Allows analysis by branch and by staff separately |
| Fixed capitalisation and abbreviations (`Mdy` to `Mandalay`, `Ygn` to `Yangon`) | Stops one branch appearing as several |
| Merged the product lookup table on Product ID | Adds Product and Category names |
| Added `Sales`, `Day name` and `Month name` columns | Enables revenue, weekday and monthly analysis |

---

## Analysis Process

1. **Prepared the data** in Power Query and loaded it as an Excel Table.
2. **Built PivotTables** for each business question, using Sum of Sales, Sum of Qty and counts.
3. **Created PivotCharts** from the pivots and linked them with slicers.
4. **Added KPI cards** for total sales, invoice lines, average sale, units sold and top branch.
5. **Wrote a short insight under each chart** so the dashboard can be understood without explanation.
6. **Checked the numbers** against the raw table to confirm totals match across charts.

---

## Project Files

| File | Description |
|---|---|
| [Padauk Mart 2025 Sales Dashboard.xlsx](/Project1/Padauk%20Mart%202025%20Sales%20Dashboard.xlsx) | Full workbook: data, pivots, dashboard |
| [images/dashboard.png](/Images/Picture1.png) | Dashboard screenshot |

---

## Key Findings and Insights

### Sales trend
- Monthly sales rose from **8.0M (Jan) to 10.6M (Apr), up 32%**, with one dip in February (7.7M).
- Sale lines grew from 277 to 379 (+37%), so growth came from more transactions rather than larger baskets. Average sale per line slipped from about 29.0K to 28.0K.

### Branches
- **Yangon Downtown** is the top branch with **11.0M (31% of sales)**. With Yangon Hlaing (8.2M), the two Yangon branches bring in **53%** of sales.
- Yangon Downtown had the highest sales in every month, peaking at 3.5M in April.
- **Mandalay doubled** from 1.2M in January to 2.4M in April.
- Naypyitaw fell from 1.8M in March to 1.1M in April.
- Average price per unit is similar across branches (about 9.1K to 9.7K), so branch gaps come from sales volume, not pricing.

### Products and categories
- **Rice 5kg** is the best seller with **10.8M (30% of sales)**. Rice, Cooking Oil and Coffee Mix together make up about 58% of revenue.
- Bottled Water sells 394 units but earns only 1.9M: high volume, low value.
- **Food (55%) and Drinks (27%)** make up 83% of revenue. Food grew from 4.1M to 5.7M (+39%).
- The February dip came from Drinks (2.5M to 1.8M) and Personal Care (1.0M to 0.6M). Food and Household did not fall.

### Weekdays
- Wednesday (33.1K) and Saturday (32.8K) have the highest average sale. Monday (26.8K) and Sunday (27.0K) are lowest.
- Sunday has the most sale lines (186) but small average sales: busy, but low spend.

### Staff
- **Ko Aung** (Yangon Downtown) leads with **6.4M (18% of sales)**, about 1.3x the next best seller.
- The top three staff (Ko Aung, Ma Thida, Ma Hnin) generate about 44% of sales.

### Payments
- Cash is the most used method (**625 transactions, 52%**), followed by Mobile Pay (414, 35%) and Card (152, 13%).
- **Mobile Pay grew fastest**, from 83 transactions in January to 137 in April (+65%). Card use stayed flat at 33 to 50 per month.
- By sales value: Cash 50%, Mobile Pay 37%, Card 13%.

---

## Recommendations

| Finding | Suggested action |
|---|---|
| Two Yangon branches produce 53% of sales | Protect stock levels and staffing at these branches; study what works there for other branches |
| Mandalay doubled while Naypyitaw fell in April | Review what drove Mandalay's growth and check Naypyitaw for stock or staffing issues |
| Wednesday and Saturday have the highest average sale; Sunday is busy but low-spend | Promote bundles or higher-value items on Sundays and Mondays |
| Rice 5kg is 30% of revenue | Keep it consistently in stock and review supplier risk |
| Bottled Water is high volume, low value | Pair it with higher-margin items in offers |
| Personal Care and Drinks dipped in February | Check for stock gaps or seasonal demand before next February |
| Mobile Pay is growing; Card is flat | Promote mobile wallet offers, which customers already prefer over cards |

*These are suggestions based on four months of sales data. Profit margins and costs are not in the dataset.*

---

## Limitations

- Only four months of data (Jan to Apr 2025), so seasonality cannot be measured.
- The dataset has sales only. There are no cost or margin figures, so profitability is not analysed.
- The **Total Invoice** KPI (1,191) counts sale lines. The data has **659 unique invoices**.

---

## Conclusion

This project shows a full analysis workflow in Excel: cleaning raw files with Power Query, summarising with PivotTables, and presenting results in an interactive dashboard. The main takeaway is that Padauk Mart's sales are growing through more transactions, led by the Yangon branches, Rice 5kg and Food, with Mobile Pay rising quickly. Building it taught me to validate numbers across charts, define metrics carefully (lines versus invoices, count versus value), and write insights that non-technical readers can understand.

---

## Contact

- **GitHub:** [htetpaingyeTheAnalyst](https://github.com/htetpaingyeTheAnalyst)
- **LinkedIn:** [your-name](https://www.linkedin.com/in/your-profile)
