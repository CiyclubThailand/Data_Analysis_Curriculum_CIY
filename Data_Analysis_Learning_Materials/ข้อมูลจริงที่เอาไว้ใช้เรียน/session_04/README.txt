คาบ 4 – Pandas: ทำความสะอาดข้อมูล

ไฟล์: sales_dirty.csv
- มี missing (amount ว่าง, date ว่าง), รูปแบบวันที่ไม่เหมือนกัน (01/08/2025), NA เป็นข้อความ
- มีแถวซ้ำ (id 1 กับ 11 เหมือนกัน)

ใช้สำหรับ: isna(), dropna(), fillna(), astype(), to_datetime(), drop_duplicates()
