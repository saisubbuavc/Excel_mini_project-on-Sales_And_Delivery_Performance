# Excel Mini Project — Solutions & Logic

## Deliverables
- `Excel_Mini_Project_Solutions.xlsx` — completed order-level data, KPI answers, analysis tables, charts, and dashboard.
- This README — calculation logic and interpretation for each question in the supplied project brief.

## Source data and scope
The workbook uses the supplied `M2S7_Excel_Mini_Project_data.xlsx` dataset (500 rows, 19 source columns). The completed workbook retains the source fields and adds calculated fields on the `Calculated_Data` sheet. All amounts are in the same currency/unit as the source `Price` and `Delivery_Charge`; no currency symbol was supplied.

## Calculation conventions
1. **Order grain:** one source row represents one order line/order in this dataset. `Order_ID` is distinct across all 500 rows.
2. **Discount mapping:** `FLAT8` = 8%, `FLAT10` = 10%, `FLAT15` = 15%, `FLAT20` = 20%, and `DEL0` = 0% discount.
3. **DEL0 handling:** in addition to having 0% discount, `DEL0` makes the applied delivery charge zero, regardless of the original `Delivery_Charge` field.
4. **Delivery status:** compare actual calendar days (`Delivery_Date - Order_Date`) with `Estimated_Days_to_Deliver`: greater = `Late`; equal = `Intime`; less = `BeforeTime`.
5. **Customer-level average age:** average age is calculated once per distinct `Customer_ID` to avoid weighting customers with multiple orders more heavily.
6. **Highest customer:** interpreted as the customer with the highest cumulative adjusted sales (sum of `Amount_with_Delivery_Charge`), not the customer with the single largest individual order.
7. **Most ordered product:** ranked by distinct `Order_ID` count. The supporting table also includes total units ordered, so order frequency and unit volume can be compared.
8. **Adjusted sales:** `Discounted_Amount + Applied_Delivery_Charge`.

## Questions 1–4: KPI logic and answers

| # | KPI | Logic | Result |
|---|---|---|---:|
| 1a | Total Unique Customers | Distinct count of `Customer_ID` | 100 |
| 1b | Highest Order Amount Customer | Customer with greatest cumulative adjusted sales | Jodi Whitney (CID174) — 13,056.68 |
| 1c | Average Customer Age | Average `Age` over distinct customers | 42.48 |
| 2a | Total Orders Placed | Distinct count of `Order_ID` | 500 |
| 2b | Average Days to Deliver | Average of `Delivery_Date - Order_Date` in calendar days | 4.002 |
| 2c | Orders with 0 Delivery Charge | Count rows with `Coupon_Code = DEL0` / applied delivery charge = 0 | 102 |
| 3a | Total Unique Products | Distinct count of `Product_ID` | 50 |
| 3b | Most Ordered Product | Highest distinct order count by `Product_ID` | PID036 — 17 orders |
| 3c | Product with Highest Adjusted Sales | Highest product-level sum of adjusted sales | PID027 — 18,899.28 |
| 4a | Sum Total of Amount generated | Sum of `Price × Quantity` | 364,289.49 |
| 4b | Sum Total of Discount offered | Sum of `Amount × Discount_Percent` | 37,963.73 |
| 4c | Total Amount after Discount | Sum of `Amount - Discount_Amount` | 326,325.76 |
| 4d | Total Amount after Discount and Delivery Charge | Sum of `Discounted_Amount + Applied_Delivery_Charge` | 347,189.76 |

## Questions 5–11: calculated columns

These fields are added to `Calculated_Data`:

| # | New column | Logic / Excel-style formula |
|---|---|---|
| 5 | `Days_to_Deliver` | `=Delivery_Date-Order_Date` (calendar-day difference) |
| 6 | `Amount` | `=Price*Quantity` |
| 7 | `Discount_Percent` | Map coupon: `FLAT8`→8%, `FLAT10`→10%, `FLAT15`→15%, `FLAT20`→20%, `DEL0`→0%. |
| 8 | `Discount_Amount` | `=Amount*Discount_Percent` |
| 8 | `Discounted_Amount` | `=Amount-Discount_Amount` |
| 9 | `Applied_Delivery_Charge` | `=IF(Coupon_Code="DEL0",0,Delivery_Charge)` |
| 9 | `Amount_with_Delivery_Charge` | `=Discounted_Amount+Applied_Delivery_Charge` |
| 10 | `Full_Name` | `=TRIM(First_Name&" "&Last_Name)` |
| 11 | `Delivery_Status` | `=IF(Days_to_Deliver>Estimated_Days_to_Deliver,"Late",IF(Days_to_Deliver=Estimated_Days_to_Deliver,"Intime","BeforeTime"))` |

**Note on Question 8:** The brief asks for a discounted amount. The workbook includes both `Discount_Amount` (the value of the discount) and `Discounted_Amount` (the remaining amount after discount) to make the logic explicit.

## Questions 12–17: visualizations

The charts are on the `Dashboard` sheet, with their source summaries on `Analysis`.

| # | Visualization | Chart data / method |
|---|---|---|
| 12 | Top 10 customers by highest total sales | Rank customers by sum of `Amount_with_Delivery_Charge`; chart the top 10. |
| 13 | Top 7 most ordered products and percentage | Rank products by distinct order count; donut chart shows order count and percentage of all orders. Percentage denominator = all 500 orders. |
| 14 | City-wise total orders — funnel | City order counts are ranked descending. The workbook uses a descending horizontal bar chart as a funnel-style representation because native Excel funnel chart creation is not supported by the workbook-generation library used. The city/order values are preserved in the analysis table. |
| 15 | City-wise adjusted sales | Sum `Amount_with_Delivery_Charge` by city; display as a bar chart. |
| 16 | Coupon usage count | Count source rows/orders per `Coupon_Code`; display as a pie chart. |
| 17 | Order month and gender adjusted sales | Group by calendar month of `Order_Date` and `Gender`, sum adjusted sales, show the cross-tab in `Analysis` and a clustered column chart on the dashboard. |

## Workbook navigation
- **Dashboard:** KPI tiles and six charts.
- **KPI_Summary:** all numeric KPI answers plus the calculation notes.
- **Calculated_Data:** original columns plus all derived columns, formatted as an Excel table.
- **Analysis:** chart-source summary tables, including customer, product, city, coupon, and month/gender summaries.

## Recalculation / refresh
The workbook contains calculated result values rather than live Excel formulas in every derived cell, so the displayed answers are immediately available without requiring formula recalculation. If source rows are edited or appended, recalculate the derived columns and summary tables using the logic above before relying on the dashboard.
