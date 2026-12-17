# -*- coding: utf-8 -*-
"""Data tables from มยผ.1301/1302-61 (ฉบับปรับปรุงครั้งที่ 1, พ.ศ. 2561)
กรมโยธาธิการและผังเมือง — used by auto_seismic_mayp.py

Sources (page refs to the official PDF):
  - ตารางที่ 1.4-1  Ss, S1 รายจังหวัด/อำเภอ ทั่วประเทศ (ยกเว้นแอ่งกรุงเทพฯ) .... p.12-30
  - ตารางที่ 1.4-2  ค่าสัมประสิทธิ์ชั้นดิน Fa ................................ p.23
  - ตารางที่ 1.4-3  ค่าสัมประสิทธิ์ชั้นดิน Fv ................................ p.24
  - ตารางที่ 1.4-5  Sa ออกแบบ (damping 5%) 10 โซนแอ่งกรุงเทพฯ ............. p.32
  - ตารางที่ 1.5-1  ตัวประกอบความสำคัญอาคาร (Occupancy Category) ......... p.34
  - ตารางที่ 2.3-1  R, Omega0, Cd ตามระบบโครงสร้าง (subset) ............... p.39-41

NOTE: ตาราง 1.4-1 ถูกแปลงมาจาก OCR ของไฟล์ PDF ทางการ (กรมโยธาธิการฯ) แบบ
อัตโนมัติ — ก่อนใช้งานจริงควรสุ่มตรวจค่า Ss/S1 ของอำเภอที่ใช้เทียบกับต้นฉบับ PDF
อีกครั้ง โซนแอ่งกรุงเทพฯ (10 โซน) ให้ผู้ใช้ระบุหมายเลขโซนเองจากแผนที่รูปที่ 1.4-5
ในมาตรฐาน (ไม่ auto-detect จากอำเภอ เพราะข้อมูลผังโซนใน PDF อ่านด้วย OCR ได้ไม่
น่าเชื่อถือพอสำหรับงานคำนวณ)
"""
import json
import os
import unicodedata

_THIS_DIR = os.path.dirname(os.path.abspath(__file__))


def load_ss_s1_table():
    """{province: {amphoe: {"Ss": float, "S1": float}}} for the whole country
    except the Bangkok basin (14-province soft-soil basin, handled separately).
    Keys are normalized to Unicode NFC -- Thai text can have more than one
    valid codepoint sequence for the same visible string (e.g. sara am ำ vs
    nikhahit+aa), and OCR-derived text plus a GUI text widget round-trip are
    both plausible places for that to drift, so normalize once here and
    again on any string compared against these keys (see select_site_ss_s1
    in auto_seismic_mayp.py) rather than relying on the raw bytes matching."""
    path = os.path.join(_THIS_DIR, "mayp1301_ss_s1.json")
    with open(path, encoding="utf-8") as f:
        raw = json.load(f)
    return {
        unicodedata.normalize("NFC", prov): {
            unicodedata.normalize("NFC", amp): rec for amp, rec in amps.items()
        }
        for prov, amps in raw.items()
    }


# ตารางที่ 1.4-2: Site Coefficient Fa (interpolate on Ss between anchor points)
# anchor Ss values -> Fa per site class
FA_TABLE_SS = [0.25, 0.50, 0.75, 1.00, 1.25]
FA_TABLE = {
    "A": [0.8, 0.8, 0.8, 0.8, 0.8],
    "B": [1.0, 1.0, 1.0, 1.0, 1.0],
    "C": [1.2, 1.2, 1.1, 1.0, 1.0],
    "D": [1.6, 1.4, 1.2, 1.1, 1.0],
    "E": [2.5, 1.7, 1.2, 0.9, 0.9],
}

# ตารางที่ 1.4-3: Site Coefficient Fv (interpolate on S1 between anchor points)
FV_TABLE_S1 = [0.1, 0.2, 0.3, 0.4, 0.5]
FV_TABLE = {
    "A": [0.8, 0.8, 0.8, 0.8, 0.8],
    "B": [1.0, 1.0, 1.0, 1.0, 1.0],
    "C": [1.7, 1.6, 1.5, 1.4, 1.3],
    "D": [2.4, 2.0, 1.8, 1.6, 1.5],
    "E": [3.5, 3.2, 2.8, 2.4, 2.4],
}

SITE_CLASSES = ["A", "B", "C", "D", "E"]
SITE_CLASS_LABELS = {
    "A": "A - หินแข็ง (Hard Rock)",
    "B": "B - หิน (Rock)",
    "C": "C - ดินแข็ง (Very Dense Soil / Soft Rock)",
    "D": "D - ดินปกติ (Stiff Soil) — ค่าเริ่มต้นถ้าไม่มีข้อมูลดิน",
    "E": "E - ดินอ่อน (Soft Clay)",
}

# ตารางที่ 1.5-1: Importance Factor ตาม Occupancy Category
IMPORTANCE_FACTOR = {
    "I": 1.0,    # น้อย
    "II": 1.0,   # ปกติ
    "III": 1.25, # มาก
    "IV": 1.5,   # สูงมาก
}
OCCUPANCY_LABELS = {
    "I": "I (น้อย) - อาคารเกษตร/ชั่วคราว/เก็บของเล็กๆ",
    "II": "II (ปกติ) - อาคารทั่วไป",
    "III": "III (มาก) - ชุมนุมคน >300, โรงเรียน, รพ.ทั่วไป, เรือนจำ",
    "IV": "IV (สูงมาก) - รพ.ฉุกเฉิน, สถานีดับเพลิง/ตำรวจ, โรงไฟฟ้า, ศูนย์สื่อสาร",
}
# ใช้เฉพาะใน mega-panel ของ ROBOT_LAUNCHER.py: รายการเลือกโชว์แค่ระดับ (short),
# คำอธิบายเต็มโชว์แยกเป็น label อีกช่องข้างล่าง แทนที่จะยัดรวมในบรรทัดเดียว
OCCUPANCY_SHORT_LABELS = {
    "I": "I (น้อย)",
    "II": "II (ปกติ)",
    "III": "III (มาก)",
    "IV": "IV (สูงมาก)",
}
OCCUPANCY_DESCRIPTIONS = {
    "I": "อาคารเกษตร/ชั่วคราว/เก็บของเล็กๆ",
    "II": "อาคารทั่วไป",
    "III": "ชุมนุมคน >300 คน, โรงเรียน, โรงพยาบาลทั่วไป, เรือนจำ",
    "IV": "โรงพยาบาลฉุกเฉิน, สถานีดับเพลิง/ตำรวจ, โรงไฟฟ้า, ศูนย์สื่อสาร",
}

# ตารางที่ 2.3-1 (subset ของระบบที่ใช้บ่อย): (label, R, Omega0, Cd)
STRUCTURAL_SYSTEMS = [
    ("RC Ordinary Moment Frame (โครงต้านแรงดัด ค.ส.ล. ธรรมดา)", 3.0, 3.0, 2.5),
    ("RC Intermediate Moment Frame (เหนียวปานกลาง/จำกัด)", 5.0, 3.0, 4.5),
    ("RC Special Moment Frame (เหนียวพิเศษ)", 8.0, 3.0, 5.5),
    ("Steel Ordinary Moment Frame", 3.5, 3.0, 3.0),
    ("Steel Intermediate Moment Frame", 4.5, 3.0, 4.0),
    ("Steel Special Moment Frame", 8.0, 3.0, 5.5),
    ("RC Ordinary Shear Wall (Bearing Wall System)", 4.0, 2.5, 4.0),
    ("RC Special Shear Wall (Bearing Wall System)", 5.0, 2.5, 5.0),
    ("RC Ordinary Shear Wall (Building Frame System)", 5.0, 2.5, 4.5),
    ("RC Special Shear Wall (Building Frame System)", 6.0, 2.5, 5.0),
    ("Steel Ordinary Concentric Braced Frame", 3.5, 2.0, 3.5),
    ("Steel Special Concentric Braced Frame", 6.0, 2.0, 5.0),
    ("Steel Eccentric Braced Frame (Non-Moment Conn.)", 7.0, 2.0, 4.0),
    ("Steel Eccentric Braced Frame (Moment Conn.)", 8.0, 2.0, 4.0),
    ("Dual System: Special Moment Frame + Special Shear Wall", 7.0, 2.5, 5.5),
    ("Dual System: Special Moment Frame + Ordinary Shear Wall", 6.0, 2.5, 5.0),
    ("Steel System Not Detailed for Seismic", 3.0, 3.0, 3.0),
]

# ตารางที่ 1.4-5 (damping 5.0%) — Sa/g ออกแบบ วิธีแรงสถิตเทียบเท่า สำหรับ 10 โซน
# ในแอ่งกรุงเทพฯ ที่คาบ 0.01, 0.2(=SDS), 0.5, 1.0(=SD1), 2.0, 3.0, 4.0, 5.0, 6.0 วินาที
BANGKOK_BASIN_PERIODS = [0.01, 0.2, 0.5, 1.0, 2.0, 3.0, 4.0, 5.0, 6.0]
BANGKOK_BASIN_SA_5PCT = {
    1: [0.360, 0.360, 0.360, 0.181, 0.085, 0.041, 0.034, 0.024, 0.022],
    2: [0.352, 0.352, 0.352, 0.193, 0.151, 0.084, 0.047, 0.030, 0.024],
    3: [0.262, 0.262, 0.262, 0.265, 0.166, 0.085, 0.052, 0.035, 0.026],
    4: [0.287, 0.287, 0.287, 0.207, 0.163, 0.078, 0.032, 0.023, 0.020],
    5: [0.191, 0.191, 0.191, 0.199, 0.168, 0.094, 0.053, 0.037, 0.028],
    6: [0.272, 0.272, 0.272, 0.154, 0.150, 0.077, 0.042, 0.031, 0.026],
    7: [0.246, 0.246, 0.246, 0.181, 0.132, 0.084, 0.051, 0.036, 0.030],
    8: [0.162, 0.162, 0.162, 0.075, 0.041, 0.025, 0.015, 0.010, 0.008],
    9: [0.214, 0.214, 0.214, 0.156, 0.107, 0.048, 0.022, 0.014, 0.011],
    10: [0.179, 0.179, 0.179, 0.049, 0.035, 0.023, 0.014, 0.010, 0.008],
}
