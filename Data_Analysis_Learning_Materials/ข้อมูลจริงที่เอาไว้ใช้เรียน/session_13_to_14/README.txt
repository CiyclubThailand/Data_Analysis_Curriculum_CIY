คาบ 13–14 – Time series + Pivot

- daily_sales.csv: date, amount_baht → ตั้ง index เป็น date, resample('W') หรือ resample('M'), กราฟแนวโน้ม
- pivot_sales.csv: month, region, product_type, amount → pivot_table(index='month', columns='region', values='amount', aggfunc='sum') หรือ crosstab
