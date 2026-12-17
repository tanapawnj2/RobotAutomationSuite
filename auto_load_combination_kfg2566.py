# -*- coding: utf-8 -*-
"""AUTO LOAD COMBINATION (กฎกระทรวง 2566) — สร้าง Load Combination ตาม
"กฎกระทรวงกำหนดการออกแบบโครงสร้างอาคาร และลักษณะและคุณสมบัติของวัสดุที่ใช้ใน
งานโครงสร้างอาคาร พ.ศ. 2566" ข้อ 6 (วิธีหน่วยแรงที่ยอมให้) และ ข้อ 7 (วิธีตัวคูณ
ความต้านทานและน้ำหนักบรรทุก/วิธีกำลัง) — ครอบคลุม DL+LL, +Wind, +Seismic

ค่า factor เริ่มต้นของแต่ละสมการตรงตามกฎกระทรวง 2566 (ดู COMBO_TEMPLATES ด้านล่าง)
แต่แก้ไขได้จาก Panel ก่อนสร้างจริง (ROBOT_LAUNCHER.py ส่งค่า factor ที่แก้แล้วมาทาง
JSON ในคำตอบของ CONFIG_PROMPT)

ข้อ 7 วิธีกำลัง (ค่าเริ่มต้น):
  DL+LL       : 1.4D + 1.7L
  +ลม         : 0.75(1.4D+1.7L) + 1.6W   และ   0.9D + 1.6W
  +แผ่นดินไหว  : 0.75(1.4D+1.7L) + 1.0E   และ   0.9D + 1.0E

ข้อ 6 วิธีหน่วยแรงที่ยอมให้ (ค่าเริ่มต้น):
  DL+LL       : D + L
  +ลม         : D + 0.75(L+W)   และ   0.6D + W
  +แผ่นดินไหว  : D + 0.7E, D + 0.525E + 0.75L, และ 0.6D + 0.7E

(ไม่รวมชุดแรงดันดิน/น้ำ/ของเหลว และอุณหภูมิ-การหดตัว-การคืบ-การทรุดตัว ในข้อ 6(4)/7(4)/7(5)
เพราะไม่มี Load Case Nature ที่ตรงกันใน Robot ให้จับคู่อัตโนมัติได้ชัดเจน)
"""
import sys
import json
import win32com.client
import win32com.client.dynamic

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stdin.reconfigure(encoding="utf-8")
except Exception:
    pass

# Prompt ตัวเดียว จับคู่แบบ exact-text โดย ROBOT_LAUNCHER.py เพื่อเปิด Panel
# ตั้งค่าทั้งหมด (วิธี, กลุ่มที่จะสร้าง, เลือกเคส, factor ที่แก้ไขได้) ในหน้าเดียว
CONFIG_PROMPT = "กำหนดค่า Load Combination:"

NATURE_DL, NATURE_LL, NATURE_WL, NATURE_EQ = 0, 1, 2, 6
ULS, SLS = 0, 1  # IRobotCombinationType (Robot 24): 0=ULS, 1=SLS, 2=ACC

# สมการต้นแบบตามกฎกระทรวง 2566 ข้อ 6/7 -- "key" ต้องตรงกับที่ ROBOT_LAUNCHER.py ใช้
# terms: [(สัญลักษณ์, ค่า factor เริ่มต้น), ...] -- DL/LL คูณกับทุกเคสที่เลือกไว้,
# W/E คูณกับเคส wind/seismic ทีละเคส (1 combo ต่อ 1 เคส wind หรือ seismic)
COMBO_TEMPLATES = {
    "STRENGTH": [
        {"key": "DLLL", "group": "DLLL", "type": ULS, "terms": [("DL", 1.4), ("LL", 1.7)]},
        {"key": "WIND_A", "group": "WIND", "type": ULS, "terms": [("DL", 1.05), ("LL", 1.275), ("W", 1.6)]},
        {"key": "WIND_B", "group": "WIND", "type": ULS, "terms": [("DL", 0.9), ("W", 1.6)]},
        {"key": "EQ_A", "group": "SEISMIC", "type": ULS, "terms": [("DL", 1.05), ("LL", 1.275), ("E", 1.0)]},
        {"key": "EQ_B", "group": "SEISMIC", "type": ULS, "terms": [("DL", 0.9), ("E", 1.0)]},
    ],
    "ASD": [
        {"key": "DLLL", "group": "DLLL", "type": SLS, "terms": [("DL", 1.0), ("LL", 1.0)]},
        {"key": "WIND_A", "group": "WIND", "type": SLS, "terms": [("DL", 1.0), ("LL", 0.75), ("W", 0.75)]},
        {"key": "WIND_B", "group": "WIND", "type": SLS, "terms": [("DL", 0.6), ("W", 1.0)]},
        {"key": "EQ_A", "group": "SEISMIC", "type": SLS, "terms": [("DL", 1.0), ("E", 0.7)]},
        {"key": "EQ_B", "group": "SEISMIC", "type": SLS, "terms": [("DL", 1.0), ("E", 0.525), ("LL", 0.75)]},
        {"key": "EQ_C", "group": "SEISMIC", "type": SLS, "terms": [("DL", 0.6), ("E", 0.7)]},
    ],
}


def connect_robot():
    try:
        robot = win32com.client.Dispatch("Robot.Application")
        _ = robot.Project.Structure
        return robot
    except Exception:
        print("ERROR: กรุณาเปิดโปรแกรม Robot Structural Analysis และเปิดโมเดลก่อน")
        sys.exit(1)


def cleanup_test_cases(cases):
    case_col = cases.GetAll()
    to_delete = [case_col.Get(i).Number for i in range(1, case_col.Count + 1)
                 if case_col.Get(i).Name.startswith("TEST")]
    for num in to_delete:
        cases.Delete(num)
        print(f"Deleted TEST case: {num}")


def cases_by_nature(cases, nature):
    col = cases.GetAll()
    result = []
    for i in range(1, col.Count + 1):
        rc = col.Get(i)
        if rc.Type == 0 and rc.Nature == nature:  # Type 0 = Simple Case
            result.append((rc.Number, rc.Name))
    return result


def next_case_number(cases):
    col = cases.GetAll()
    max_num = 0
    for i in range(1, col.Count + 1):
        n = col.Get(i).Number
        if n > max_num:
            max_num = n
    return max_num + 1


def make_combo(cases, num, name, combo_type):
    cases.CreateCombination(num, name, combo_type, 0, 0)
    # A freshly created combo comes back from cases.Get() typed as the base
    # IRobotCase interface (no .CaseFactors). CastTo would fix that too, but
    # internally calls gencache's on-demand module generation for the named
    # interface -- exactly what kept crashing on a stale gen_py cache.
    # dynamic.Dispatch() resolves .CaseFactors via plain IDispatch instead,
    # sidestepping gencache entirely.
    return win32com.client.dynamic.Dispatch(cases.Get(num))


def add_factors(combo, case_factor_pairs):
    cf = combo.CaseFactors
    for case_num, factor in case_factor_pairs:
        cf.New(case_num, factor)


def fmt(x):
    return f"{x:g}"


def build_combo_for_template(cases, combo_num, template, factors_for_key,
                              dl_nums, ll_nums, wl_or_eq_num, wl_or_eq_name):
    """สร้าง 1 combination จาก template หนึ่งชุด (ให้ wl_or_eq_num/name เป็น None
    ถ้า template ไม่มีเทอม W หรือ E) คืน (name, type)"""
    name_parts = []
    pairs = []
    for symbol, default_val in template["terms"]:
        val = factors_for_key.get(symbol, default_val)
        if symbol == "DL":
            pairs += [(n, val) for n in dl_nums]
            name_parts.append(f"{fmt(val)}DL")
        elif symbol == "LL":
            pairs += [(n, val) for n in ll_nums]
            name_parts.append(f"{fmt(val)}LL")
        elif symbol in ("W", "E"):
            pairs.append((wl_or_eq_num, val))
            name_parts.append(f"{fmt(val)}({wl_or_eq_name})")
    name = "+".join(name_parts)
    combo = make_combo(cases, combo_num, name, template["type"])
    add_factors(combo, pairs)
    return name, template["type"]


def main():
    robot = connect_robot()
    cases = robot.Project.Structure.Cases
    cleanup_test_cases(cases)

    dl = cases_by_nature(cases, NATURE_DL)
    ll = cases_by_nature(cases, NATURE_LL)
    wl = cases_by_nature(cases, NATURE_WL)
    eq = cases_by_nature(cases, NATURE_EQ)

    print("=" * 60)
    print("AUTO LOAD COMBINATION (กฎกระทรวง 2566)")
    print("=" * 60)
    # แถวรูปแบบนี้ ROBOT_LAUNCHER.py จะจับด้วย regex เพื่อสร้าง panel ตั้งค่า
    # อย่าเปลี่ยนรูปแบบโดยไม่แก้ launcher ด้วย
    for n, nm in dl:
        print(f"#DL {n} {nm}")
    for n, nm in ll:
        print(f"#LL {n} {nm}")
    for n, nm in wl:
        print(f"#WL {n} {nm}")
    for n, nm in eq:
        print(f"#EQ {n} {nm}")

    if not dl:
        print("ERROR: ไม่พบ Load Case ที่มี Nature = Dead ในโมเดล")
        sys.exit(1)

    raw = input(CONFIG_PROMPT).strip()
    if not raw or raw.lower() == "q":
        print("ยกเลิก")
        return

    try:
        cfg = json.loads(raw)
    except Exception as e:
        print(f"ERROR: รูปแบบคำตอบไม่ถูกต้อง ({e})")
        sys.exit(1)

    method = cfg.get("method", "STRENGTH")
    groups = set(cfg.get("groups", []))
    dl_nums = cfg.get("dl_nums", [])
    ll_nums = cfg.get("ll_nums", [])
    wl_nums = cfg.get("wl_nums", [])
    eq_nums = cfg.get("eq_nums", [])
    factors = cfg.get("factors", {})
    wl_name_by_num = dict(wl)
    eq_name_by_num = dict(eq)

    if not dl_nums:
        print("ERROR: ไม่ได้เลือก Dead Load case")
        sys.exit(1)

    combo_num = next_case_number(cases)
    created = 0

    for template in COMBO_TEMPLATES.get(method, []):
        if template["group"] not in groups:
            continue
        factors_for_key = factors.get(template["key"], {})
        uses_w = any(sym == "W" for sym, _ in template["terms"])
        uses_e = any(sym == "E" for sym, _ in template["terms"])

        if uses_w:
            target_nums, name_map = wl_nums, wl_name_by_num
        elif uses_e:
            target_nums, name_map = eq_nums, eq_name_by_num
        else:
            target_nums, name_map = [None], {}

        for target in target_nums:
            target_name = name_map.get(target)
            name, ctype = build_combo_for_template(
                cases, combo_num, template, factors_for_key,
                dl_nums, ll_nums, target, target_name)
            label = "ULS" if ctype == ULS else "SLS"
            print(f"สร้าง Combo #{combo_num}: {name}  [{label}]")
            combo_num += 1
            created += 1

    print("-" * 60)
    print(f"เสร็จสิ้น! สร้างทั้งหมด {created} Combinations")


if __name__ == "__main__":
    main()
    input("\nกด Enter เพื่อปิด...")
