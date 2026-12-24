# Automation of Employee Expense Claims — Python & OpenPyXL  

A Python-based Excel automation project that takes a raw monthly employee expense claims workbook, cleans it, validates every claim's status, and builds a **status summary** and a department-wise spending summary. All of it is done in a Jupyter Notebook with OpenPyXL, with no manual work in Excel.

The raw file follows a finance "bronze" naming convention (`bronze_fin_expense_claims_202612.xlsx`) and arrives with realistic problems: missing Claim IDs and misspelled or blank statuses. The notebook turns it into a clean, formatted, formula-driven report.

---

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

## Files in This Repository

| File | Description |
|------|-------------|
| `automation_of_employee_expense_claims.ipynb` | Main project file: the full automation script |
| `bronze_fin_expense_claims_202612.xlsx` | Raw input workbook (42 claims) |
| `01_remove_blank_rows_and_grand_total.png` | Screenshot of the first image |
| `02_add_check_and_new_sheet.png` | Screenshot of the second image |
| `03_amount_by_department.png` | Screenshot of the third image |
| `04_column_and_freeze_panes.png` | Screenshot of the fourth image |
| `05_format_alignment_and_font.png` | Screenshot of the fifth image |
| `06_expense_claims_raw.png` | Screenshot of the sixth image |
| `07_amount_worksheet.png` | Screenshot of the seventh image |
| `08_status_summary_worksheet.png` | Screenshot of the eighth image |
| `09_claims_worksheet.png` | Screenshot of the ninth image |
| `bronze_fin_expense_claims_202612_updated.xlsx` | Output workbook generated by the notebook |

--- 

## Key Learnings

- Deleting rows in a loop must run **from the bottom up**, or the row numbers shift and rows get skipped
- Writing formulas such as `COUNTIF` and `SUMIF` as strings keeps the report **live**: it recalculates when the data changes
- A **validation flag** is safer than auto-correction when the data is financial
- Exact-match functions like `COUNTIF` are very sensitive to typos and **hidden trailing spaces**, which is why validating the data first matters
- Saving to a new `_updated` file protects the original source data
- Keeping the **raw (bronze) file untouched** and writing a separate output file mirrors a real data pipeline

---

## License

This project is open source and available under the [MIT License](LICENSE) 

---

> The project is built to practice real-world Excel automation with Python. It uses a simulated finance dataset.
