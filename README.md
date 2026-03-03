# Data Analysis Curriculum CIY

หลักสูตร Data Analysis 25 ครั้ง สำหรับ CIY.CLUB (Coach Teaching Guide)  
6 Levels: Apprentice → Enthusiast → Professional → Master → Boss → The GOAT

---

## โครงสร้างโปรเจกต์

| โฟลเดอร์/ไฟล์ | คำอธิบาย |
|----------------|----------|
| **หลักสูตร_Data_Analysis_25_ครั้ง.txt** | หลักสูตรฉบับเต็ม (ภาษาไทย) รายละเอียดทุกคาบ สำหรับโค้ช |
| **Data_Analysis_Curriculum_CIY.docx** | หลักสูตรรูปแบบ CIY (ภาษาอังกฤษ) สำหรับส่ง/พิมพ์ |
| **Data_Analysis_Curriculum_CIY.pdf** | หลักสูตรฉบับ PDF |
| **Data_Analysis_Learning_Materials/** | วัสดุเรียน: ข้อมูลจริง + ตัวอย่างโปรเจกต์ |
| **build_ciy_curriculum.py** | สคริปต์สร้างไฟล์ DOCX จากเนื้อหาหลักสูตร |
| **build_ciy_pdf.py** | สคริปต์สร้าง PDF จาก DOCX |

---

## ระดับการเรียนรู้ (6 Levels)

| Level | ชื่อ | คาบ | เนื้อหาหลัก |
|-------|------|-----|-------------|
| 1 | Apprentice | 1–4 | โหลด CSV, NumPy, Pandas อ่าน/ทำความสะอาด |
| 2 | Enthusiast | 5–8 | กรอง/groupby, Matplotlib, Pandas plot, Seaborn |
| 3 | Professional | 9–12 | Subplots, เลือกกราฟ, สถิติพรรณา, Merge |
| 4 | Master | 13–16 | Time series, Pivot, โปรเจกต์เล็ก, กำหนดหัวข้อ |
| 5 | Boss | 17–21 | โปรเจกต์: โหลด → วิเคราะห์ → กราฟ → เล่าเรื่อง → นำเสนอ |
| 6 | The GOAT | 22–25 | เว็บ, Excel, รายงานอัตโนมัติ, สรุป·แนะแนว |

---

## วัสดุเรียน (Data_Analysis_Learning_Materials)

- **ข้อมูลจริงที่เอาไว้ใช้เรียน** — ข้อมูล CSV แยกตามคาบ (session_01 ถึง session_22_to_25) สำหรับใช้สอนและฝึก
- **ตัวอย่างโปรเจค** — ตัวอย่าง 3 โปรเจกต์ พร้อมระบุว่าใช้ section (คาบ) ไหนบ้าง

ดูรายละเอียดใน [Data_Analysis_Learning_Materials/README.md](Data_Analysis_Learning_Materials/README.md)

---

## สร้าง DOCX / PDF ใหม่

```bash
# สร้างสภาพแวดล้อม (ครั้งแรก)
python3 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install python-docx reportlab

# สร้าง DOCX
python build_ciy_curriculum.py

# สร้าง PDF จาก DOCX
python build_ciy_pdf.py
```

---

## Repo

- GitHub: [CiyclubThailand/Data_Analysis_Curriculum_CIY](https://github.com/CiyclubThailand/Data_Analysis_Curriculum_CIY)
