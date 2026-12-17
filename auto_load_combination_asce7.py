# -*- coding: utf-8 -*-
"""AUTO LOAD COMBO (ASCE 7-16) — สร้าง Load Combination ตาม ASCE/SEI 7-16
Section 2.3 (LRFD / Strength Design) และ 2.4 (ASD / Allowable Stress Design)
ครอบคลุม Gravity, +Wind, +Seismic (ใช้คู่กับ AISC 360-16)

ค่า factor เริ่มต้นตรงตาม ASCE 7-16 (COMBO_TEMPLATES ด้านล่าง) แก้ไขได้จาก Panel
ของ ROBOT_LAUNCHER.py ก่อนสร้างจริง (ส่งกลับมาเป็น JSON ในคำตอบของ CONFIG_PROMPT)

LRFD (2.3.1, 2.3.6):
  1. 1.4D
  2. 1.2D + 1.6L + 0.5(Lr or S)
  3. 1.2D + 1.6(Lr or S) + (L or 0.5W)
  4. 1.2D + 1.0W + L + 0.5(Lr or S)
  5. 0.9D + 1.0W
  6. 1.2D + Ev + Eh + L + 0.2S
  7. 0.9D - Ev + Eh
ASD (2.4.1, 2.4.5):
  1. D                       5. D + 0.6W
  2. D + L                   6. D + 0.75L + 0.75(0.6W) + 0.75(Lr or S)
  3. D + (Lr or S)           7. 0.6D + 0.6W
  4. D + 0.75L + 0.75(Lr or S)
  8. D + 0.7Ev + 0.7Eh       9. D + 0.525Ev + 0.525Eh + 0.75L + 0.75S
 10. 0.6D - 0.7Ev + 0.7Eh

Ev = 0.2 S_DS D (12.4.2.2) รวมเข้าไปใน factor ของ D (S_DS = 0 -> ไม่คิด Ev)
Robot ไม่มี Nature "Roof Live" -> ผู้ใช้เลือกเองว่า Live case ไหนเป็น Lr
ไม่รวม R (Rain) เพราะ Robot ไม่มี Nature ที่ตรงกัน
"(Lr or S)", W, E: สร้าง 1 combo ต่อ 1 เคส (ทุกทิศลม/แผ่นดินไหวที่เลือก)
"""
import sys
import json
import time
from dataclasses import dataclass

try:
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stdin.reconfigure(encoding="utf-8")
except Exception:
    pass

# Prompt ตัวเดียว ROBOT_LAUNCHER.py จับแบบ exact-text เพื่อเปิด Panel ตั้งค่า ASCE
CONFIG_PROMPT = "กำหนดค่า Load Combination (ASCE 7-16):"

NATURE_DL, NATURE_LL, NATURE_WL, NATURE_SN, NATURE_EQ = 0, 1, 2, 3, 6
ULS, SLS = 0, 1  # IRobotCombinationType: 0=ULS, 1=SLS

# terms: (symbol, default factor)
#   D  = ทุก Dead case รวมกัน      L = ทุก Live case (ยกเว้นที่เลือกเป็น Lr)
#   X  = Lr หรือ S ทีละเคส          S = Snow ทีละเคส
#   W  = Wind ทีละเคส               E = Seismic (Eh) ทีละเคส
#   Ev = สัมประสิทธิ์ของ Ev (= 0.2 S_DS D) บวกเข้า factor ของ D
# need: สัญลักษณ์ที่ต้องมีเคส ไม่มี = ไม่สร้างสมการนั้น (สัญลักษณ์อื่นที่ไม่มีเคสจะถูกตัดทิ้ง)
COMBO_TEMPLATES = {
    "LRFD": [
        {"key": "L1", "label": "1.4D", "group": "GRAVITY", "terms": [("D", 1.4)]},
        {"key": "L2", "label": "1.2D+1.6L+0.5(Lr/S)", "group": "GRAVITY",
         "terms": [("D", 1.2), ("L", 1.6), ("X", 0.5)]},
        {"key": "L3a", "label": "1.2D+1.6(Lr/S)+L", "group": "GRAVITY", "need": ["X"],
         "terms": [("D", 1.2), ("X", 1.6), ("L", 1.0)]},
        {"key": "L3b", "label": "1.2D+1.6(Lr/S)+0.5W", "group": "WIND", "need": ["X"],
         "terms": [("D", 1.2), ("X", 1.6), ("W", 0.5)]},
        {"key": "L4", "label": "1.2D+1.0W+L+0.5(Lr/S)", "group": "WIND",
         "terms": [("D", 1.2), ("W", 1.0), ("L", 1.0), ("X", 0.5)]},
        {"key": "L5", "label": "0.9D+1.0W", "group": "WIND", "terms": [("D", 0.9), ("W", 1.0)]},
        {"key": "L6", "label": "1.2D+Ev+Eh+L+0.2S", "group": "SEISMIC",
         "terms": [("D", 1.2), ("Ev", 1.0), ("E", 1.0), ("L", 1.0), ("S", 0.2)]},
        {"key": "L7", "label": "0.9D-Ev+Eh", "group": "SEISMIC",
         "terms": [("D", 0.9), ("Ev", -1.0), ("E", 1.0)]},
    ],
    "ASD": [
        {"key": "A1", "label": "D", "group": "GRAVITY", "terms": [("D", 1.0)]},
        {"key": "A2", "label": "D+L", "group": "GRAVITY", "terms": [("D", 1.0), ("L", 1.0)]},
        {"key": "A3", "label": "D+(Lr/S)", "group": "GRAVITY", "need": ["X"],
         "terms": [("D", 1.0), ("X", 1.0)]},
        {"key": "A4", "label": "D+0.75L+0.75(Lr/S)", "group": "GRAVITY", "need": ["X"],
         "terms": [("D", 1.0), ("L", 0.75), ("X", 0.75)]},
        {"key": "A5", "label": "D+0.6W", "group": "WIND", "terms": [("D", 1.0), ("W", 0.6)]},
        {"key": "A6", "label": "D+0.75L+0.75(0.6W)+0.75(Lr/S)", "group": "WIND",
         "terms": [("D", 1.0), ("L", 0.75), ("W", 0.45), ("X", 0.75)]},
        {"key": "A7", "label": "0.6D+0.6W", "group": "WIND", "terms": [("D", 0.6), ("W", 0.6)]},
        {"key": "A8", "label": "D+0.7Ev+0.7Eh", "group": "SEISMIC",
         "terms": [("D", 1.0), ("Ev", 0.7), ("E", 0.7)]},
        {"key": "A9", "label": "D+0.525Ev+0.525Eh+0.75L+0.75S", "group": "SEISMIC",
         "terms": [("D", 1.0), ("Ev", 0.525), ("E", 0.525), ("L", 0.75), ("S", 0.75)]},
        {"key": "A10", "label": "0.6D-0.7Ev+0.7Eh", "group": "SEISMIC",
         "terms": [("D", 0.6), ("Ev", -0.7), ("E", 0.7)]},
    ],
}
METHOD_TYPE = {"LRFD": ULS, "ASD": SLS}


@dataclass
class Combo:
    key: str
    name: str
    ctype: int
    pairs: list          # [(case number, factor)]


def fmt(x: float) -> str:
    return f"{x:g}"


def _one_at_a_time(symbol: str, cases: dict) -> list:
    """Cases a term takes one at a time: X = roof live then snow."""
    if symbol == "X":
        return list(cases.get("Lr", [])) + list(cases.get("S", []))
    return list(cases.get(symbol, []))


def plan_combos(method: str, groups, cases: dict, factors: dict | None = None,
                sds: float = 0.0) -> list[Combo]:
    """cases: {"D","L","Lr","S","W","E": [(number, name), ...]} -> combinations to
    create, in template order (one per wind / seismic / roof-load case)."""
    factors = factors or {}
    out = []
    for t in COMBO_TEMPLATES[method]:
        if t["group"] not in groups:
            continue
        f = {s: float(factors.get(t["key"], {}).get(s, v)) for s, v in t["terms"]}
        loops = [s for s, _ in t["terms"] if s in ("X", "S", "W", "E")]
        if any(not _one_at_a_time(s, cases) for s in loops if s in t.get("need", []) or s in ("W", "E")):
            continue
        choices = [[None]]                       # cartesian product over the one-at-a-time terms
        for s in loops:
            options = _one_at_a_time(s, cases) or [None]
            choices = [c + [o] for c in choices for o in options]
        for combo in choices:
            picked = dict(zip(loops, combo[1:]))
            parts, pairs = [], []
            for s, _ in t["terms"]:
                v = f[s]
                if s == "D":
                    v = round(v + f.get("Ev", 0.0) * 0.2 * sds, 4)
                    parts.append(f"{fmt(v)}DL")
                    pairs += [(n, v) for n, _ in cases["D"]]
                elif s == "L":
                    if cases.get("L"):
                        parts.append(f"{fmt(v)}LL")
                        pairs += [(n, v) for n, _ in cases["L"]]
                elif s == "Ev":
                    continue
                elif picked.get(s) is not None:
                    n, nm = picked[s]
                    parts.append(f"{fmt(v)}({nm})")
                    pairs.append((n, v))
            out.append(Combo(t["key"], "+".join(parts), METHOD_TYPE[method], pairs))
    return out


# --- Robot side ---------------------------------------------------------------------

def connect_robot():
    import win32com.client
    try:
        robot = win32com.client.Dispatch("Robot.Application")
        _ = robot.Project.Structure
        return robot
    except Exception:
        print("ERROR: กรุณาเปิดโปรแกรม Robot Structural Analysis และเปิดโมเดลก่อน")
        sys.exit(1)


def cases_by_nature(cases, nature):
    col = cases.GetAll()
    out = []
    for i in range(1, col.Count + 1):
        rc = col.Get(i)
        if rc.Type == 0 and rc.Nature == nature:          # simple cases only
            out.append((rc.Number, rc.Name))
    return out


def next_case_number(cases):
    col = cases.GetAll()
    return max([col.Get(i).Number for i in range(1, col.Count + 1)] or [0]) + 1


def create_combo(cases, num, combo: Combo):
    import win32com.client.dynamic
    cases.CreateCombination(num, combo.name, combo.ctype, 0, 0)
    # plain IDispatch for CaseFactors (same as auto_load_combination_kfg2566.py)
    rc = win32com.client.dynamic.Dispatch(cases.Get(num))
    cf = rc.CaseFactors
    for case_num, factor in combo.pairs:
        cf.New(case_num, factor)


def main():
    try:
        import robot_windows
        if not robot_windows.wait_until_no_robot_dialogs():
            print("ERROR: Robot ยังมีกล่องข้อความค้างอยู่ — ปิดแล้วรันใหม่")
            sys.exit(1)
    except ImportError:
        pass
    robot = connect_robot()
    cases = robot.Project.Structure.Cases
    found = {"DL": cases_by_nature(cases, NATURE_DL), "LL": cases_by_nature(cases, NATURE_LL),
             "SN": cases_by_nature(cases, NATURE_SN), "WL": cases_by_nature(cases, NATURE_WL),
             "EQ": cases_by_nature(cases, NATURE_EQ)}

    print("=" * 60)
    print("AUTO LOAD COMBO (ASCE 7-16) — LRFD / ASD")
    print("=" * 60)
    # S_DS saved by AUTO SEISMIC for this model -> "#SDS 0.4568" prefills the panel
    try:
        import seismic_memory
        site = seismic_memory.load_site(robot.Project.FileName)
        line = seismic_memory.sds_line(site)
        if line:
            print(line)
        elif site and site.get("zone") is not None:
            print(f"หมายเหตุ: AUTO SEISMIC ของโมเดลนี้ใช้แอ่งกรุงเทพฯ (โซน {site['zone']}) "
                  "ไม่มีค่า SDS — กรอกเองถ้าต้องการคิด Ev")
    except Exception:
        pass
    # ROBOT_LAUNCHER.py อ่านแถวรูปแบบนี้ด้วย regex เพื่อสร้าง Panel — อย่าเปลี่ยนรูปแบบ
    for kind, rows in found.items():
        for n, nm in rows:
            print(f"#{kind} {n} {nm}")
    if not found["DL"]:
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

    method = cfg.get("method", "LRFD")
    names = {n: nm for rows in found.values() for n, nm in rows}
    pick = lambda key: [(n, names[n]) for n in cfg.get(key, []) if n in names]
    lr = pick("lr_nums")
    lr_set = {n for n, _ in lr}
    plan_cases = {"D": pick("dl_nums"), "L": [c for c in pick("ll_nums") if c[0] not in lr_set],
                  "Lr": lr, "S": pick("sn_nums"), "W": pick("wl_nums"), "E": pick("eq_nums")}
    if not plan_cases["D"]:
        print("ERROR: ไม่ได้เลือก Dead Load case")
        sys.exit(1)
    plan = plan_combos(method, set(cfg.get("groups", [])), plan_cases,
                       cfg.get("factors", {}), float(cfg.get("sds", 0) or 0))
    if not plan:
        print("ไม่มี Combination ที่จะสร้าง (ตรวจสอบกลุ่ม/เคสที่เลือก)")
        return

    num = next_case_number(cases)
    label = "ULS" if METHOD_TYPE[method] == ULS else "SLS"
    print(f"ASCE 7-16 {method}: จะสร้าง {len(plan)} Combinations เริ่มที่ #{num}")
    for combo in plan:
        create_combo(cases, num, combo)
        print(f"สร้าง Combo #{num}: {combo.name}  [{combo.key}, {label}]")
        num += 1
        time.sleep(0.1)                     # gentle pace for Robot
    print("-" * 60)
    print(f"เสร็จสิ้น! สร้างทั้งหมด {len(plan)} Combinations")


if __name__ == "__main__":
    main()
    input("\nกด Enter เพื่อปิด...")
