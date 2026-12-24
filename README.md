# Automation of Employee Expense Claims and Analysis of Online Retail Data — Python (OpenPyXL & Pandas)

A Python-based Excel automation project that takes a raw monthly employee expense claims workbook, cleans it, validates every claim's status, and builds a **status summary** and a department-wise spending summary. All of it is done in a Jupyter Notebook with OpenPyXL, with no manual work in Excel.

A data analysis of a real-world online retail transaction dataset (December 2010 – December 2011). I cleaned the raw data, separated genuine sales from cancellations and adjustments, calculated the key business metrics, and visualized monthly, country-wise and hourly revenue patterns using Pandas.

---

# OpenPyXL Project — Automation of Employee Expense Claims  

## How the Automation Works

### Remove Blank Rows & Add a Grand Total

![Remove Blank Rows and Grand Total](OpenPyXL_Project/Images/01_remove_blank_rows_and_grand_total.png)

- Loaded the source workbook with `load_workbook()` and selected the `Claims` sheet
- Looped through the rows **from bottom to top** (`range(ws.max_row, 1, -1)`) and deleted any row with a blank Claim ID. Going backwards matters, because deleting a row shifts everything below it
- Found the row after the last claim with `ws.max_row + 1`
- Wrote a **Grand Total** label and a `=SUM(F2:F{total_row - 1})` formula underneath the Amount column

### Add a Status Check Column & Create a New Sheet

![Add Check Column and New Sheet](OpenPyXL_Project/Images/02_add_check_and_new_sheet.png)

- Added a new **Check** column (H)
- Looped through every claim and compared its status against the three valid values: **Approved, Pending, Rejected**
- Valid status → `OK`. Anything else → `Review`
- Created the **Status_Summary** sheet and wrote a `COUNTIF` formula for each status

### Summarize Spending by Department

![Amount by Department](OpenPyXL_Project/Images/03_amount_by_department.png)

- Created the **Amount** sheet with a Department and Total column
- Looped through the five departments (IT, Sales, Accounts, HR, Operations) and wrote a `SUMIF` formula for each, summing the Amount column where the Department matches

### Column Widths & Freeze Panes

![Column Width and Freeze Panes](OpenPyXL_Project/Images/04_column_and_freeze_panes.png)

- Set column widths for the Claims and Amount sheets so the data is readable
- Froze the header row with `ws.freeze_panes = 'A2'`

### Professional Formatting

![Formatting Alignment and Font](OpenPyXL_Project/Images/05_format_alignment_and_font.png)

- Applied the same header style to all three sheets: **bold white text, centered, dark navy fill (`#17324D`)**
- Saved the result as a separate `_updated.xlsx` file, so the **original raw file is never overwritten**

---

## Before vs After

| | Raw File | Updated File |
|---|----------|--------------|
| Claims | 42 | 38 |
| Total Amount | 280,900 | 265,750 |
| Sheets | 1 (Claims) | 3 (Claims, Status_Summary, Amount) |
| Status validation | None | `Check` column (OK / Review) |
| Formatting | Plain | Navy headers, column widths, frozen header |

--- 

## Raw Data — Before Automation

![Expense Claims Raw](OpenPyXL_Project/Images/06_expense_claims_raw.png)

The raw `Claims` sheet has 7 columns: **Claim ID, Date, Department, Employee, Category, Amount, Status**. Problems found:

| Problem | Where | Count |
|---------|-------|-------|
| Blank Claim ID | CLM-1005, 1014, 1023, 1031 positions | 4 rows |
| Misspelled status | `Aproved`, `Pendng`, `Rejcted` | 3 rows |
| Trailing space in status | `Approved ` | 1 row |
| Missing status | CLM-1027 | 1 row |

---  

## Output Workbook

### Status Summary Sheet

![Status Summary Worksheet](OpenPyXL_Project/Images/08_status_summary_worksheet.png)

| Status | Count |
|--------|-------|
| Approved | 21 |
| Pending | 9 |
| Rejected | 3 |

### Amount by Department Sheet

![Amount Worksheet](OpenPyXL_Project/Images/07_amount_worksheet.png)

| Department | Total |
|------------|-------|
| Accounts | 97,900 |
| IT | 63,750 |
| Sales | 44,550 |
| Operations | 37,250 |
| HR | 22,300 |
| **Grand Total** | **265,750** |

### Claims Sheet (with Check column)

![Claims Worksheet](OpenPyXL_Project/Images/09_claims_worksheet.png)

Five claims were flagged `Review` and need a human decision:

| Claim ID | Status Found | Issue | Amount |
|----------|--------------|-------|--------|
| CLM-1003 | `Aproved` | Misspelling | 5,000 |
| CLM-1010 | `Pendng` | Misspelling | 25,100 |
| CLM-1018 | `Approved ` | Trailing space | 6,000 |
| CLM-1027 | *(blank)* | Missing status | 10,450 |
| CLM-1036 | `Rejcted` | Misspelling | 3,200 |

**Flagged total: 49,750** (about 18.7% of all claim value)

---

## Key Findings

- **Accounts** is the biggest spender at 97,900, about 37% of all claims, driven by high-value audit fees
- **IT** is second at 63,750, mainly from large equipment and software claims
- **HR** is the smallest at 22,300 and has only 2 claims
- Of the 38 clean claims, **21 are Approved, 9 are Pending and 3 are Rejected**
- **5 claims (13%)** have invalid statuses and are held out for review
- Cleaning removed **4 rows with no Claim ID**, worth **15,150** in total

---

## Design Notes & Limitations

- **The `Check` column flags problems but does not fix them.** I chose this on purpose, because silently correcting a financial status could hide a real error. A reviewer should confirm each flagged claim
- **`Status_Summary` counts only exact matches**, so it shows 33 of 38 claims. The other 5 are the flagged rows
- **Department totals include every status** (Approved, Pending and Rejected), so they show total claimed value, not approved spend
- Rows with a blank Claim ID are **deleted**, not repaired. This assumes they are invalid entries

---

## Tools Used

| Tool | Purpose |
|------|---------|
| Python | Core automation logic |
| OpenPyXL | Reading, editing, styling and writing the Excel workbook |
| Jupyter Notebook | Building and documenting the script step by step |
| Microsoft Excel | Live formulas (`SUM`, `COUNTIF`, `SUMIF`) and checking the output |

--- 

## Key Learnings

- Deleting rows in a loop must run **from the bottom up**, or the row numbers shift and rows get skipped
- Writing formulas such as `COUNTIF` and `SUMIF` as strings keeps the report **live**: it recalculates when the data changes
- A **validation flag** is safer than auto-correction when the data is financial
- Exact-match functions like `COUNTIF` are very sensitive to typos and **hidden trailing spaces**, which is why validating the data first matters
- Saving to a new `_updated` file protects the original source data
- Keeping the **raw (bronze) file untouched** and writing a separate output file mirrors a real data pipeline

---

# Pandas Project — Analysis of Online Retail Data   

## Project at a Glance

| Metric | Value |
|--------|-------|
| Raw Transactions | 541,909 |
| Transactions After Cleaning | 524,878 |
| Total Revenue | 10,642,110.80 |
| Total Units Sold | 5,572,420 |
| Unique Invoices (Sales) | 19,960 |
| Average Order Value | 533.17 |
| Countries | 38 |
| Period Covered | 1 Dec 2010 – 9 Dec 2011 |

---

## Dataset Overview

| Column | Description |
|--------|-------------|
| `InvoiceNo` | Invoice number (starts with `C` if cancelled) |
| `StockCode` | Product code |
| `Description` | Product name |
| `Quantity` | Units per line (negative for returns) |
| `InvoiceDate` | Date and time of the invoice |
| `UnitPrice` | Price per unit |
| `CustomerID` | Customer identifier |
| `Country` | Customer country |

**Scale:** 25,900 invoices · 4,372 customers · 4,070 products · 38 countries

---

## Data Quality Review

| Issue | Finding | Action |
|-------|---------|--------|
| Duplicate rows | 5,268 | Removed (541,909 → 536,641) |
| Cancelled invoices (`C` prefix) | 9,251 rows | Excluded from sales |
| Negative unit price | 2 rows (`Adjust bad debt`, −11,062.06) | Excluded from sales |
| Missing `Description` | 1,454 rows | Kept (does not affect revenue) |
| Missing `CustomerID` | 135,080 rows (24.9%) | Kept for revenue analysis |
| Date stored as text | `InvoiceDate` | Converted to datetime |

---

## Analysis Workflow

| Step | What I did |
|------|-----------|
| 1 | Loaded the data and checked shape, types, missing values and duplicates |
| 2 | Converted `InvoiceDate` to datetime |
| 3 | Created **Year, Month, Day and Hour** columns |
| 4 | Removed duplicate rows |
| 5 | Investigated cancellations and negative prices |
| 6 | Built a clean **sales** table with `Quantity > 0` and `UnitPrice > 0` |
| 7 | Created a **Revenue** column (`Quantity × UnitPrice`) |
| 8 | Analyzed revenue by month, year, hour, product and country |
| 9 | Visualized monthly, country and hourly revenue |

---

## Analysis & Visualizations

### Monthly Revenue

![Monthly Revenue Analysis](Pandas_Project/Images/01_monthly_revenue_analysis.png)

| Month | Revenue |
|-------|---------|
| Jan | 689,811.61 |
| Feb | 522,545.56 |
| Mar | 716,215.26 |
| Apr | 536,968.49 |
| May | 769,296.61 |
| Jun | 760,547.01 |
| Jul | 718,076.12 |
| Aug | 757,841.38 |
| Sep | 1,056,435.19 |
| Oct | 1,151,263.73 |
| **Nov** | **1,503,866.78** |
| Dec | 1,459,243.06 |

Revenue stays between roughly 520K and 770K from January to August, then climbs sharply from September and peaks in **November**.

### Top 10 Countries by Revenue

![Top 10 Countries by Revenue](Pandas_Project/Images/02_top_ten_countries_by_revenue.png)

| Rank | Country | Revenue |
|------|---------|---------|
| 1 | United Kingdom | 9,001,744.09 |
| 2 | Netherlands | 285,446.34 |
| 3 | EIRE | 283,140.52 |
| 4 | Germany | 228,678.40 |
| 5 | France | 209,625.37 |
| 6 | Australia | 138,453.81 |
| 7 | Spain | 61,558.56 |
| 8 | Switzerland | 57,067.60 |
| 9 | Belgium | 41,196.34 |
| 10 | Sweden | 38,367.83 |

### Hourly Revenue

![Hourly Revenue Analysis](Pandas_Project/Images/03_hourly_revenue_analysis.png)

| Peak Rank | Hour | Revenue |
|-----------|------|---------|
| 1 | 10:00 AM | 1,444,814.77 |
| 2 | 12:00 PM | 1,439,324.66 |
| 3 | 3:00 PM | 1,350,333.31 |

Sales begin around 7 AM, build through the morning, stay high until about 3 PM, and then fall steadily to almost nothing after 7 PM.

### Top 5 Products by Revenue

| Product | Revenue |
|---------|---------|
| DOTCOM POSTAGE | 206,248.77 |
| REGENCY CAKESTAND 3 TIER | 174,156.54 |
| PAPER CRAFT , LITTLE BIRDIE | 168,469.60 |
| WHITE HANGING HEART T-LIGHT HOLDER | 106,236.72 |
| PARTY BUNTING | 99,445.23 |

### Top 5 Products by Quantity

| Product | Units Sold |
|---------|-----------|
| PAPER CRAFT , LITTLE BIRDIE | 80,995 |
| MEDIUM CERAMIC TOP STORAGE JAR | 78,033 |
| WORLD WAR 2 GLIDERS ASSTD DESIGNS | 54,951 |
| JUMBO BAG RED RETROSPOT | 48,371 |
| WHITE HANGING HEART T-LIGHT HOLDER | 37,872 |

---

## Key Findings

- Total revenue is 10.64M from 19,960 invoices, an average order value of about 533
- November is the strongest month (1.50M), and September to December brings in about 49% of all revenue
- The United Kingdom generates 84.6% of revenue. The next largest country, the Netherlands, is only about 3% of the UK's figure
- Trading hours matter: 9 AM to 3 PM brings in about 84% of revenue, with peaks at 10 AM, 12 PM and 3 PM
- 2011 accounts for 9.82M of revenue and 2010 for 0.82M, but 2010 covers only December
- About 25% of transactions have no `CustomerID`, which limits customer-level analysis

---

## Tools Used

| Tool | Purpose |
|------|---------|
| Python | Core analysis |
| Pandas | Cleaning, filtering and aggregation |
| Matplotlib | Bar and line charts |
| Jupyter Notebook | Running the analysis step by step |

---

## Key Learnings

- Real transaction data is not all sales. Cancellations, adjustments, postage and manual entries must be separated before measuring revenue
- Checking `Quantity` and `UnitPrice` for negative values catches returns and bad-debt entries that would distort totals
- Extracting **Month and Hour** from a timestamp makes time-pattern analysis simple with `groupby`
- Sorting a result and **reading it back** is a good sanity check. A "top products" list that shows 1-unit items means the sort order is wrong
- A partial-period dataset can make year or month comparisons misleading, so the date range needs checking first

---

---

## License

This project is open source and available under the [MIT License](LICENSE) 

---

> The project is built to practice real-world Excel automation with OpenPyXL and data analysis with Pandas.
