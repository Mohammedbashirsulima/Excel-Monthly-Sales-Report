# Steps I Followed

**Goal:** Complete the April sales report for the A2 Mountain Bike Frame so Lucas can present it at the monthly sales review.

---

## Step 1: Open the file and understand the data

1. Download and open `A2_Mountain_Bike_April_2023_Sales_Report.xlsx` in Microsoft Excel.
2. Open the sheet **A2Mountain Bike Frames**. It is the only sheet in the workbook.
3. Review the data in rows 4–33. It has one row per day in April, with four columns:
   - **Date**
   - **Number of Units Sold**
   - **Unit Price**
   - **Total** (sales in US dollars for that day)
4. The empty results block is in cells **C35:C40**. This is where the formulas go.

---

## Step 2: Create the calculations

| Cell | What it shows | Formula | Function |
|---|---|---|---|
| `C35` | Total revenue for April | `=SUM(E4:E33)` | SUM |
| `C36` | Total units sold in April | `=SUM(C4:C33)` | SUM |
| `C37` | Lowest number of units sold in a day | `=MIN(C4:C33)` | MIN |
| `C38` | Largest number of units sold in a day | `=MAX(C4:C33)` | MAX |
| `C39` | Number of days in the month | `=COUNT(B4:B33)` | COUNT |
| `C40` | Average daily revenue | `=AVERAGE(E4:E33)` | AVERAGE |

### Dates of the lowest and highest sales days

- **`D37`:** the date of the lowest sales day. Result: 30 April 2023.
- **`D38`:** the date of the highest sales day. Result: 16 April 2023.

### Tips that helped

- **Check the range.** If you use AutoSum or the Insert Function wizard, Excel may suggest the wrong range. Always select the correct cells yourself.
- **Dates are numbers.** Excel stores dates as numbers, so `COUNT` works on the Date column to give the number of days.
- **Formatting follows the source.** `C35` and `C40` show dollar amounts because they use the same Accounting format as the revenue column (E4:E33).

---

## Step 3: Check the results

| Metric | Result |
|---|---|
| Total revenue | $23,059,600 |
| Total units sold | 115,298 |
| Lowest units in a day | 2,560 (30 April) |
| Largest units in a day | 4,921 (16 April) |
| Days in month | 30 |
| Average daily revenue | $768,653 |

---

## Conclusion

I used the five core Excel functions, **SUM, COUNT, AVERAGE, MAX and MIN**, to turn 30 days of raw sales data into a clear monthly report. These functions apply to almost any business or personal spreadsheet. The finished report gives Lucas the numbers he needs for the sales review meeting.
