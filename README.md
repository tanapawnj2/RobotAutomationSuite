# Robot Automation Suite

ชุดเครื่องมืออัตโนมัติสำหรับ **Autodesk Robot Structural Analysis** (ทดสอบกับ Robot 2024 / v24.0)
รวมทุกเครื่องมือไว้ในโปรแกรมเดียว (`Robot Automation Suite.exe`) กดปุ่มแล้วกรอกค่าผ่านหน้าต่าง ไม่ต้องพิมพ์ใน Console

## เครื่องมือ

**สร้าง Load / Combination**
| ปุ่ม | ทำอะไร |
|---|---|
| AUTOLOAD (กฎกระทรวง) | สร้าง Combination มาตรฐานจาก DL / LL / Wind |
| AUTO LOAD_FACTOR | สร้าง Combination ด้วย Factor ที่กำหนดเอง (Dead / Live / Wind / Seismic ติ๊กเลือกได้) |
| AUTO LOAD COMBO (กฎกระทรวง 2566) | Combination ตามกฎกระทรวง 2566 ข้อ 6/7 (วิธีกำลัง / ASD) |
| AUTO LOAD COMBO (ASCE 7-16) | Combination ตาม ASCE 7-16 ข้อ 2.3 (LRFD) / 2.4 (ASD) — Lr, S, W, E, Ev (เติม S<sub>DS</sub> จาก AUTO SEISMIC ให้อัตโนมัติ) |
| AUTO SEISMIC (มยผ.1301-61) | คำนวณและสร้างแรงแผ่นดินไหวสถิตเทียบเท่า ตาม มยผ.1301/1302-61 |

**จัดการ Case**: DELETE COMBINATION, DELETE LOAD CASE, RE-ORDER LOAD

**ตรวจสอบและรายงาน**
| ปุ่ม | ทำอะไร |
|---|---|
| ANALYSIS & STEEL VERIFY | รัน Analysis แล้วตรวจสอบ Steel Design ตาม section ที่เลือก |
| SCREEN CAPTURE | Capture ภาพโครงสร้างและทุก Load Case เข้า Printout Composition |
| AUTOREPORT | ทำเล่มรายการคำนวณ Word: ปก, Design Criteria, ภาพ (เลือกมุมกล้องได้), ตารางข้อมูล, Maximum Ratio of Efficiency, Member Verification เรียงตามตาราง |

## วิธีใช้ (ไฟล์ Release)

1. ดาวน์โหลด `RobotAutomationSuite-vX.Y.Z.zip` จากหน้า [Releases](../../releases) แล้วแตกไฟล์ไว้ในโฟลเดอร์เดียวกันทั้งหมด
2. ติดตั้ง [Python 3.12+](https://www.python.org/downloads/) (ติ๊ก *Add python.exe to PATH*) แล้วติดตั้งไลบรารี:
   ```
   pip install -r requirements.txt
   ```
   (ตัว `.exe` เป็นหน้าต่างควบคุม เครื่องมือแต่ละตัวรันเป็นสคริปต์ Python ที่อยู่ข้างๆ `.exe`)
3. เปิด Robot และเปิดโมเดลก่อน แล้วเปิด `Robot Automation Suite.exe`
4. เปิดใช้งานครั้งแรกจะมีหน้าต่าง **ตั้งค่าเริ่มต้น** ให้กรอก Author / Address (หัวกระดาษ), Author ที่ปก (เช่น ชื่อบริษัท) และหัวเรื่องปก — แก้ภายหลังได้ที่ปุ่ม **⚙ ตั้งค่า** บนหน้าหลัก
5. AUTOREPORT ต้องมี Microsoft Word

## หมายเหตุ

- ทุกค่า Factor แก้ไขได้ก่อนสร้างจริง — ผู้ออกแบบต้องตรวจสอบผลใน Robot เองก่อนนำไปใช้
- ถ้า Robot มีกล่องข้อความค้าง (เช่น "Do you want to save changes?") เครื่องมือจะรอให้ผู้ใช้ปิดเอง ไม่กดแทน
- หน้าต่างปรับตามขนาดจอ (เลื่อนด้วยลูกกลิ้งเมาส์เมื่อจอเตี้ย)

## สำหรับนักพัฒนา

```
pip install -r requirements.txt
python -m pytest tests
python -m PyInstaller --noconfirm --onefile --windowed --name "Robot Automation Suite" ROBOT_LAUNCHER.py
```
