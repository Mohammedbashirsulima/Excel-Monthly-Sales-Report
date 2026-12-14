# Monthly Sales Report in Excel: A2 Mountain Bike Frame (April 2023)

An Excel case study that turns 30 days of raw sales data into a one-glance monthly sales summary, using core Excel functions (`SUM`, `AVERAGE`, `COUNT`, `MAX`, `MIN`).

**Tools:** Microsoft Excel · Formulas · Descriptive statistics · Business reporting

---

## Business Problem

Lucas needs to present the sales results of one of Adventure Works' most popular products, the **A2 Mountain Bike Frame**, at the monthly sales review meeting. The task was to add formulas to the worksheet so the report answers the questions a sales review always asks:

- How much revenue did we make this month?
- How many units did we sell, and how much did daily sales vary?
- What were the best and worst days?
- What does a typical day look like?

## Dataset

| Item | Detail |
|---|---|
| File | `Dataset_Exercises_File.xlsx` |
| Period | 1–30 April 2023 (30 daily records) |
| Columns | Date · Number of Units Sold · Unit Price · Total |
| Unit price | Constant at $200 |
| Data quality | No missing values; `Total` is calculated as `Units × Unit Price` |

## Formulas Used

| Metric | Cell | Formula | Result |
|---|---|---|---|
| Total Revenue | `C35` | `=SUM(E4:E33)` | **$23,059,600** |
| Total Units Sold in Month | `C36` | `=SUM(C4:C33)` | **115,298** |
| Lowest Number of Units Sold | `C37` | `=MIN(C4:C33)` | **2,560** |
| Largest Number of Units Sold | `C38` | `=MAX(C4:C33)` | **4,921** |
| Days in Month | `C39` | `=COUNT(B4:B33)` | **30** |
| Average Daily Revenue | `C40` | `=AVERAGE(E4:E33)` | **$768,653** |

All results are live formulas, so the report updates automatically if the daily figures change.

## Key Insights

- **April revenue reached $23.06M** from 115,298 units, an average of about 3,843 units per day.
- **Best day: 16 April**, with 4,921 units ($984,200). **Weakest day: 30 April**, with 2,560 units ($512,000), roughly half of the peak.
- **Daily sales varied widely**: the best day sold about 92% more units than the worst day.
- **Sales softened late in the month**: units sold in 16–30 April were about 4.8% lower than in 1–15 April (56,231 vs 59,067).

## Repository Contents

| File | Description |
|---|---|
| `Dataset_Exercises_File.xlsx` | Workbook with the daily data and the completed summary formulas |
| `Steps-I-Followed.md` | Step-by-step notes on how the report was built |
| `README.md` | Project overview and results |

## How to Use

1. Download `Dataset_Exercises_File.xlsx`.
2. Open the sheet **A2Mountain Bike Frames**.
3. The summary block in rows 35–40 shows the results. Click any cell in column C to see its formula.

## Skills Demonstrated

Excel formulas · Aggregation functions · Data validation and checking · Turning raw data into business-ready metrics · Clear documentation

---

**Author:** Mohamed Bashier · Data Analyst · Power BI (PL-300) · Fabric Analytics Engineer (DP-600)
[LinkedIn](https://www.linkedin.com/in/mohamedbashirh-dabi)
