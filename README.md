# Excel Retail Sales Analysis

An interactive Excel report analyzing retail sales performance, customer demographics, and supplier unit pricing across 7 international markets. Built with dynamic formulas, dropdown filters, and automatically updating charts—no macros or VBA required.

## Dataset & Workbook Structure

The workbook (`retail_sales_analysis.xlsx`) contains **1,441 transactions** across **7 countries** (`DE`, `ES`, `FR`, `GB`, `IT`, `NL`, `US`), **17 suppliers**, **314 unique products**, and **4 age groups** (`15-30`, `31-45`, `46-60`, `61-75`), totaling **$205,116.56** in retail revenue.

| Sheet | Purpose |
| :--- | :--- |
| `Customer` | Source transaction dataset (country, age, gender, total retail price, unit price, supplier, product) with an `AGE HELP` helper column (`LEFT`). |
| `Sum of retail prices` | Dynamic revenue breakdown comparing 4 selected countries and 4 suppliers filtered by gender (`F`/`M`) and age range, paired with a clustered chart. |
| `MAX-MIN Prices` | Supplier-level unit price explorer switching dynamically between **Minimum** and **Maximum** unit price, returning the exact price, country, and age group for all 17 suppliers. |

## Preview

### Dynamic Revenue Breakdown
![Sum of retail prices](screenshots/sum_of_retail_prices.png)

### Supplier Unit Price Explorer (Maximum)
![MAX-MIN Prices (Maximum)](screenshots/max_min_prices.png)

## Key Insights

* **Top & weakest markets:** **Italy** generates the highest revenue (**$45,760.92**, **22.3%** of total sales, avg. **$173.34**/transaction), whereas **France** records the lowest (**$8,993.96**, **4.4%**, avg. **$55.18**).
* **Supplier concentration:** **Eclipse Inc** leads total sales (**$67,780.00**, **33.0%**, 459 transactions). Together with **3Top Sports** (**$48,677.47**), the top 2 suppliers generate **56.8%** of total revenue.
* **Customer segments:** The **15–30** age group drives the highest total revenue (**$74,609.07**, **36.4%**), while the **31–45** segment has the highest average transaction value (**$151.64**). Overall average order value is **$142.34** (median: **$111.30**).
* **Gender split:** Male customers account for **53.9%** of transactions (**$110,162.39**, avg. **$141.78**), and female customers for **46.1%** (**$94,954.17**, avg. **$143.00**).
* **Unit price range:** Unit prices span from **$0.95** (*Teamsports Inc* — *Shoelace Black 100 Cm*, Spain, age 31–45) to **$98.55** (*Eclipse Inc* — *Big Guy Men's Air Mickey 95 Running Shoes*, Italy, age 46–60), with a mean of **$38.45**.

## Excel Techniques Used

* **Multi-criteria aggregation:** `SUMIFS` for dynamic revenue sums across gender, age range, supplier, and country.
* **Dynamic MIN/MAX lookup without modern-only errors:** `AGGREGATE` (functions `15` and `14`, ignoring division errors) combined with `IF` to toggle between minimum and maximum unit prices.
* **Multi-column reverse/composite lookup:** `VLOOKUP` + `CHOOSE` matching concatenated supplier and unit price keys to retrieve the corresponding country and age group (`LEFT`).
* **Interactive controls:** Data Validation dropdown lists (`F2`, `F3`, `C10:C13` on `Sum of retail prices`; `I3` on `MAX-MIN Prices`), dynamic headers, AutoFilter, and linked chart titles/series.

## How to Use

1. Download `retail_sales_analysis.xlsx` and open it in **Microsoft Excel**.
2. On **`Sum of retail prices`**, use the dropdowns in:
   * `F2` — select gender (`F` / `M`),
   * `F3` — select age range (`15-30`, `31-45`, `46-60`, `61-75`),
   * `C10:C13` — choose up to 4 country codes to compare on the table and chart.
3. On **`MAX-MIN Prices`**, switch cell `I3` between **`Minimum`** and **`Maximum`** to refresh the table, chart title, unit prices, and country/age group labels.

## Contact

* **GitHub:** [zuzannawozniak25](https://github.com/zuzannawozniak25)
* **LinkedIn:** *(add your LinkedIn profile URL here)*
* **Email:** zuzannawozniak25@gmail.com
