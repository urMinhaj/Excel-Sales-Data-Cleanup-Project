# Karnaphuli Electronics Ltd. — Messy Sales Data Cleanup (Excel Project)

## Project Overview
This project cleans, standardizes, validates, and analyzes a messy sales dataset (Jan–Jun 2026) for **Karnaphuli Electronics Ltd.** using **Microsoft Excel**. The raw data is preserved untouched, while all cleaning, formula-based standardization, outlier correction, and summary reporting are structured across dedicated sheets.

## Key Files
- `Sales_Data_Cleaning_Project.xlsx`
  - **`Raw_Sales_Data`**: Original unmodified raw dataset.
  - **`Working`**: Cleaned dataset converted into a structured Excel Table (`Clean_Data`, `A1:M481`) with a calculated `Net Sales` column.
  - **`Cleaning_Log`**: Complete documentation of every data issue, rows affected, fixes applied, and Task 12 summary answers.
  - **`Product_Master`**: Reference pricing sheet used for outlier verification.
  - **`Project_Brief`**: Original task guidelines and business context.
- `Sales_Data_Cleaning_Project_Dashboard.xlsx`
  - Extended workbook containing supporting lookup tables (`Products`, `Cities`, `Calendar`), 5 dynamic PivotTables (`Pivots`), and an interactive `Dashboard` with connected Slicers.

## Data Cleaning Steps Performed
1. **Structure & Headers**: Removed merged title rows and trimmed extra spaces from headers.
2. **Blank & Duplicate Rows**: Removed fully blank rows (~42) and deduplicated hidden duplicate `Order ID` records after trimming/case normalization.
3. **Text Standardization**: Cleaned `Customer Name` using `TRIM`, `CLEAN`, `SUBSTITUTE(...,CHAR(160)," ")`, and `PROPER`.
4. **Category & City Mapping**: Unified inconsistent variants (`Dhk → Dhaka`, `Ctg/Chittagong → Chattogram`, `Comilla → Cumilla`, `Barisal → Barishal`, `COD → Cash on Delivery`).
5. **Date Formatting**: Converted mixed/text dates into true Excel dates formatted as `DD-MMM-YYYY`.
6. **Numeric & Discount Cleanup**: Converted `Quantity`, `Unit Price`, and `Discount` into proper numeric/percentage formats.
7. **Phone Number Formatting**: Stripped `+88`, spaces, and hyphens, restoring missing leading zeros into standardized 11-digit text format.
8. **Outlier Correction**: Fixed abnormal quantities (`200 → 2`, `300 → 3`), negative/wrong unit prices (`-18990 → 18990`, `-3250 → 3250`, `48000 → 4800`, `129000 → 12900`) cross-checked with `Product_Master`, and future year dates (`2027 → 2026`).
9. **Missing Data Handling**: Preserved missing `Sales Rep` (14 rows) and blank `Phone` fields as empty without fabrication.
10. **Net Sales Calculation**: Added `Net Sales = Quantity × Unit Price × (1 - Discount)` and formatted the range as the `Clean_Data` Excel Table.

## Key Summary Results (Task 12)
- **Total Unique Orders**: `480`
- **Total Net Sales**: `24,246,764.35`
- **Top-Selling City**: **Chattogram** (`7,081,649.25`)
- **Top-Selling Category**: **Mobile** (`9,792,660.70`)

### Net Sales by City
| City | Net Sales |
| :--- | ---: |
| Chattogram | 7,081,649.25 |
| Dhaka | 6,344,638.05 |
| Barishal | 3,326,116.55 |
| Cumilla | 2,284,516.20 |
| Khulna | 2,097,898.25 |
| Sylhet | 1,850,547.10 |
| Rajshahi | 1,261,398.95 |

### Net Sales by Category
| Category | Net Sales |
| :--- | ---: |
| Mobile | 9,792,660.70 |
| Laptop | 6,046,300.00 |
| TV | 3,902,970.00 |
| Home Appliance | 3,414,445.00 |
| Accessories | 1,090,388.65 |

## Tools Used
- Microsoft Excel (Data Cleaning, Formulas, Tables, `SUMIF`, Data Validation)

---

# Karnaphuli Electronics — Sales Dashboard (Jan–Jun 2026)

An interactive, executive-ready Excel sales dashboard built to analyze six months of retail performance for **Karnaphuli Electronics** across divisions, product categories, payment methods, and sales representatives.

![Karnaphuli Electronics Sales Dashboard](dashboard-preview.png)

## Key Highlights
- **Total Net Sales:** ৳24.25M (Jan–Jun 2026)
- **Top Category:** Mobile (৳9.79M / 40.39% of total revenue)
- **Top Division:** Chattogram (38.63%), followed by Dhaka (26.17%)
- **Payment Breakdown:** bKash (29.53%), Card (23.96%), Nagad (23.62%), Cash on Delivery (22.90%)
- **Top Sales Reps:** Sharmin Akter (৳5.22M) and Rony Barua (৳5.21M)

## What's Inside the Workbook (`Sales_Data_Cleaning_Project_Dashboard.xlsx`)
- `Sales` — Cleaned transaction dataset (`Clean_Data`)
- `Product_Master`, `Products`, `Cities`, `Calendar` — Supporting lookup & date tables
- `Cleaning_log` — Documentation of data cleaning steps (fixing trailing spaces/inconsistencies such as `bKash` vs `Bkash`, removing blanks)
- `Pivots` — 5 dynamic PivotTables powering all charts
- `Dashboard` — Interactive view featuring 3 connected slicers (**City**, **Category**, **Quarter**)

## Features & Visual Design
- Modern card-style layout with a cohesive color palette (Deep Navy `#1B365D`, Vibrant Teal `#00A896`, Warm Amber `#F39C12`, Coral `#E74C3C`)
- Clean axis scaling displayed in **Millions**
- Brand-aligned colors in the **Payment Method** doughnut chart (`bKash`, `Nagad`, `Card`, `COD`)
- Full cross-filtering across all 5 charts via connected Slicers

## Tools Used
- Microsoft Excel (PivotTables, PivotCharts, Slicers, Data Cleaning)
