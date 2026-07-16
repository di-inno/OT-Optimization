# FM Scheduler Site v6.2 — Corporate Preset Shift + Company Output

ระบบจัดตารางเวรและวางแผน OT รายไซต์ โดยใช้ **Corporate preset shift code** เช่น `A-ช1`, `A-ช1/ช2`, `A-บ3/ด5-1`, `Hช1` แทนการสร้างกะง่าย ๆ แบบ M/A/N

## สิ่งใหม่ใน v6.2

- เพิ่ม dropdown `รหัส coverage` ในชีต `08_กำลังคนตามTOR` และ `09_ความต้องการทักษะตามTOR`
- รายการ dropdown สร้างจาก coverage ที่ตรวจรูปแบบแล้วใน preset segment library
- รายการถูกฝังใน Excel validation โดยตรง จึงไม่มีชีตช่วยให้ผู้ใช้สับสน
- ไฟล์ตารางเวรแสดงรหัสแบบบริษัทโดยตัด `A-` ด้านหน้า เช่น `A-ช1` แสดงเป็น `ช1`
- เพิ่มสรุปจำนวนทุกกะรายวันและรายเดือนท้ายตารางเวร
- เพิ่มแถว `รวมเวรตามตารางเวร` และ `รวมจำนวนเวรตาม TOR`
- เพิ่มกล่องสรุปท้ายไฟล์: เวรตาม TOR, เวรตามตาราง และ OT รวม
- เก็บรหัส preset ต้นฉบับไว้ในชีต `รายละเอียด preset` เพื่อการตรวจสอบย้อนหลัง

## สิ่งใหม่หลักจาก v6

- นำเข้า Corporate shift master 309 รหัส
- แยกแต่ละ preset เป็นช่วงเวลาแบบ structured:
  - `REGULAR`
  - `OT_FIXED`
  - `HOLIDAY_WORK`
  - `MANUAL`
- รองรับ OT ก่อนเริ่มงานจริงด้วย day offset ติดลบ
- รองรับเวลา 24.00, 24.30 และกะข้ามวัน
- OT คำนวณจาก segment ที่กำหนด ไม่ใช่ `ชั่วโมงรวม - 8`
- MILP เลือก **หนึ่ง preset ต่อพนักงานต่อวัน** จึงไม่เกิดกรณีคนเดียวเติม TOR slot เดิมซ้ำ
- Composite preset หนึ่งรหัสสามารถ cover หลาย TOR block
- ตรวจ minimum rest จากเวลาเริ่ม/สิ้นสุดจริง
- แยก leave relaxation ออกจาก skill/level relaxation
- Minimum technician level หมายถึงอย่างน้อย N คนต่อ coverage ไม่ใช่ทุกคนต้องมีระดับนั้น
- ใช้สิทธิ์ OT ทั้งระดับพนักงานและตำแหน่ง
- Optimizer ใช้รหัส corporate preset จริงภายในระบบ แต่ตารางเวรแสดงรหัสแบบบริษัทโดยตัด `A-`

## โครงสร้าง Template

- `01_ข้อมูลพนักงาน`
- `02_รายการทักษะ`
- `03_ทักษะพนักงาน`
- `04_คำขอพนักงาน`
- `05_ระยะทางบ้านถึงไซต์`
- `06_คำขอพิเศษไซต์`
- `07_กะสำเร็จรูป` — master 309 รหัส
- `07A_ช่วงเวลากะ` — regular/OT/holiday segment
- `08_กำลังคนตามTOR` — ใช้ `รหัส coverage` เช่น ช1, บ1, ด1
- `09_ความต้องการทักษะตามTOR`
- `10_วันหยุด`
- `11_สิทธิ์OT`
- `12_ระดับช่างต่อกะ`
- `13_สิทธิ์ใช้กะ`
- `14_ตั้งค่าระบบ`

## Templates ที่รวมมา

1. `FM_Input_Template_Preset.xlsx` — template เริ่มต้น
2. `FM_Dummy_Siam_Preset.xlsx` — scenario ปกติ
3. `FM_Test_Shortage_Preset.xlsx` — พนักงานไม่พอ
4. `FM_Test_SkillGap_Preset.xlsx` — ทักษะไม่ครบ
5. `FM_Test_FixedOT_Preset.xlsx` — composite preset และ fixed OT
6. `FM_Test_Holiday_Preset.xlsx` — กะวันหยุด
7. `FM_Test_RestRule_Preset.xlsx` — OT ก่อนงานจริงและ rest rule

## ติดตั้ง

```bash
cd FM_Scheduler_Site_v6_2_Company_Output
python -m venv venv
```

Windows:

```bash
venv\Scripts\activate
pip install -r requirements.txt
```

Mac/Linux:

```bash
source venv/bin/activate
pip install -r requirements.txt
```

## เปิดระบบ

```bash
streamlit run app.py
```

จากนั้นเปิด URL ที่ Streamlit แสดง เช่น `http://localhost:8501`

## ทดสอบระบบ

```bash
python integration_test.py
```

ระบบจะทดสอบ normal, shortage, skill gap, fixed OT และ holiday scenarios พร้อมสร้างไฟล์ใน `exports/`

## สร้าง Template ใหม่

```bash
python template_generator.py
```

## นำเข้า Corporate shift master เวอร์ชันใหม่

วางไฟล์ใน `reference/` แล้วรัน:

```bash
python shift_master_import.py reference/กะการทำงาน.xlsx
python template_generator.py
```

## หลักการของ OT

- `REGULAR`: ไม่คิด OT cost
- `OT_FIXED`: ชั่วโมงและ multiplier มาจาก `07A_ช่วงเวลากะ`
- `HOLIDAY_WORK`: ชั่วโมงและ multiplier มาจาก preset วันหยุด
- `extra_pay_cost = paid_hours × hourly_wage × pay_multiplier`

กรณีข้อความต้นทางไม่ชัด เช่น WFH, งานนอกสถานที่, OT เที่ยง, กะไม่แน่นอน หรือรหัสผสมการลา จะถูกตั้ง `ต้องตรวจสอบ=ใช่` และไม่ถูก optimizer ใช้โดยค่าเริ่มต้น

## หมายเหตุการใช้งานจริง

- เลือก `ใช้ในไซต์=ใช่` เฉพาะ preset ที่ไซต์ใช้จริง
- ตรวจช่วงเวลา, coverage, paid hours และ multiplier ของ preset ที่มี `ต้องตรวจสอบ=ใช่`
- Site Manager ต้องตรวจผลก่อนประกาศตารางหรือส่ง payroll
- ระบบเหมาะกับไซต์ขนาดเล็กประมาณไม่เกิน 20–25 คน
