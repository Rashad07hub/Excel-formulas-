# Excel Formulas for Data Analysis

A practical reference of **106 Excel questions with formula answers**, written
the way a data analyst uses Excel day to day: totals, conditional counts,
dates, profitability, lookups, text cleaning, ranking and Top-N analysis.

👉 **Open [`excel-formulas.md`](excel-formulas.md) to browse all questions.**

## Topics

| Part | Topic | Example functions |
| --- | --- | --- |
| 1 | Basic data analysis | `SUM`, `AVERAGE`, `MAX`, `MIN`, `COUNTA` |
| 2 | Counting and conditional analysis | `COUNTIF`, `COUNTIFS` |
| 3 | Conditional totals | `SUMIF`, `SUMIFS` |
| 4 | Date analysis | `DATEDIF`, `TODAY`, `YEAR`, `MONTH`, `TEXT` |
| 5 | Profitability analysis | margins, contribution |
| 6 | Logical analysis | `IF`, `IFS`, `AND`, `OR` |
| 7 | Lookup functions | `XLOOKUP`, `VLOOKUP`, `INDEX` / `MATCH` |
| 8 | Text analysis | `TRIM`, `PROPER`, `UPPER`, `TEXTBEFORE`, `TEXTAFTER` |
| 9 | Ranking and Top-N | `RANK.EQ`, `LARGE`, `SORT`, `TAKE` |
| 10 | Advanced analyst questions | YTD / MTD, YoY growth, repeat customers, `LET`, `UNIQUE`, `MEDIAN` |

## Example

Sales for Electronics in the North region:

```excel
=SUMIFS(
  SalesData[Sales],
  SalesData[Category], "Electronics",
  SalesData[Region], "North"
)
```

## How to use

All formulas use an Excel Table named **`SalesData`** with structured
references. The table has these columns:

`Order_ID`, `Order_Date`, `Delivery_Date`, `Customer_ID`, `Customer_Name`,
`Gender`, `Age`, `Region`, `Category`, `Product_Name`, `Salesperson`,
`Quantity`, `Sales`, `Cost`, `Profit`, `Payment_Method`, `Order_Status`,
`Customer_Rating`

To try them: put your data in Excel, select it, press **Ctrl + T** to make a
table, and rename the table to `SalesData` under **Table Design → Table Name**.

## About me

I'm Md Rashadul Islam, a data analyst who works with Excel, SQL, Python,
Power BI and Looker Studio. Open to freelance data analysis projects.
