# Excel Retail Sales Analysis

An interactive Excel report analyzing retail sales and supplier unit prices across 7 countries (`DE`, `ES`, `FR`, `GB`, `IT`, `NL`, `US`). Built with dynamic formulas, dropdown filters, and automatically updating charts.

## Workbook Structure

| Sheet | Description |
| :--- | :--- |
| `Customer` | Source dataset (1,441 rows: country, age, gender, total retail price, unit price, supplier, product) + helper column `AGE HELP` (`LEFT`). |
| `Sum of retail prices` | Dynamic revenue table and chart comparing 4 selected countries and 4 suppliers by gender (`F`/`M`) and age range. |
| `MAX-MIN Prices` | Supplier price explorer switching between **Minimum** and **Maximum** unit price for all 17 suppliers, showing the matching country and age group. |

## Preview

### Sum of Retail Prices (`M`, age `46–60`)
![Sum of retail prices](screenshots/sum_of_retail_prices.png)

### Maximum Unit Price by Supplier
![MAX-MIN Prices (Maximum)](screenshots/max_min_prices.png)

## What Stands Out in the Report

* **Sum of retail prices (`M`, age `46–60`):** **Eclipse Inc in Germany (`DE`)** records the highest single bar (**$2,248.90**), while **Italy (`IT`)** is the only country with sales across all four suppliers (led by **3Top Sports** at **$1,498.70**). **France (`FR`)** and the **United Kingdom (`GB`)** record sales from only two of the four suppliers.
* **Highest max unit prices:** **Eclipse Inc** (**$98.55**, Italy, age `46–60`) and **Pro Sportswear Inc** (**$98.00**, Spain, age `46–60`).
* **Lowest max unit prices:** **Teamsports Inc** (**$1.20**, France, age `31–45`) and **Roll-Over Inc** (**$1.45**, France, age `31–45`).

## Excel Skills Used

* `SUMIFS` for multi-criteria revenue sums
* `AGGREGATE` + `IF` for dynamic MIN/MAX unit prices
* `VLOOKUP` + `CHOOSE` + `LEFT` to pull the matching country and age group
* Data Validation dropdowns (`F2`, `F3`, `C10:C13`, `I3`), AutoFilter, and linked charts

## How to Use

1. Open `retail_sales_analysis.xlsx` in Microsoft Excel.
2. On **`Sum of retail prices`**, change `F2` (gender), `F3` (age range), or `C10:C13` (country codes).
3. On **`MAX-MIN Prices`**, switch `I3` between **`Minimum`** and **`Maximum`**.

## Contact

* **GitHub:** [zuzannawozniak25](https://github.com/zuzannawozniak25)
* **LinkedIn:** *[Profile](https://www.linkedin.com/in/zuzanna-woźniak-422b3a201)*
* **Email:** zuzannawozniak25@gmail.com
