import win32com.client
import sys
import re

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ตาม IRobotCaseNature: 0=Dead(Permanent) 1=Live(Exploatation) 2=Wind 3=Snow
# 4=Thermal 5=Accidental 6=Seismic
NATURE_NAME = {0: "Dead", 1: "Live", 2: "Wind", 3: "Snow", 4: "Thermal", 5: "Accidental", 6: "Seismic"}

LOAD_CASE_DELETE_PROMPT = "ลบ Load Case ไหน:"


def list_load_cases(cases):
    case_col = cases.GetAll()
    result = []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Type == 0:  # Robot 24: Type 0 = Simple Case (ไม่ใช่ Combination)
            label = NATURE_NAME.get(rc.Nature, f"?{rc.Nature}")
            result.append((rc.Number, label, rc.Name))
    return result


def parse_selection(s, valid_set):
    s = s.strip().lower()
    if s == "all":
        return set(valid_set)
    result = set()
    for part in s.split(","):
        part = part.strip()
        if not part:
            continue
        m = re.match(r"^(\d+)\s*-\s*(\d+)$", part)
        if m:
            lo, hi = int(m.group(1)), int(m.group(2))
            if lo > hi:
                lo, hi = hi, lo
            for n in range(lo, hi + 1):
                if n in valid_set:
                    result.add(n)
        else:
            try:
                n = int(part)
                if n in valid_set:
                    result.add(n)
            except ValueError:
                pass
    return result


def main():
    try:
        robot = win32com.client.Dispatch("Robot.Application")
    except Exception:
        print("ERROR: Please open Robot Structural Analysis first")
        sys.exit(1)

    cases = robot.Project.Structure.Cases
    load_cases = list_load_cases(cases)

    if not load_cases:
        print("ไม่พบ Load Case (Simple Case) ใน Project")
        return

    print("=== Load Cases in Project ===")
    print(f"{'Num':>4}  {'Nature':<10}  Name")
    print("-" * 70)
    for num, label, name in load_cases:
        # แถวรูปแบบนี้ ROBOT_LAUNCHER.py จะจับด้วย LOAD_CASE_ITEM_RE เพื่อสร้าง
        # panel เลือกหลายรายการ -- อย่าเปลี่ยนรูปแบบนี้โดยไม่แก้ launcher ด้วย
        print(f"#{num} [{label}] {name}")
    print("-" * 70)

    valid_nums = [c[0] for c in load_cases]
    valid_set = set(valid_nums)
    print(f"พบ {len(load_cases)} load cases (#{min(valid_nums)} - #{max(valid_nums)})")
    print()
    print("คำเตือน: ถ้า Load Case ที่ลบถูกใช้อยู่ใน Combination ใด ๆ การลบอาจทำให้ "
          "Combination นั้นผิดพลาดหรือถูกลบตามไปด้วย ตรวจสอบก่อนลบ")
    print()
    print("รูปแบบที่กรอกได้:  เลขเดียว / 1,3,5 / 1-5 / all / q (ออก)")
    sel = input(LOAD_CASE_DELETE_PROMPT).strip()

    if sel.lower() in ("q", "quit", "exit", ""):
        print("ยกเลิก")
        return

    to_delete = parse_selection(sel, valid_set)
    if not to_delete:
        print("ไม่พบ case number ที่ตรงกับที่เลือก")
        return

    case_map = {c[0]: c for c in load_cases}
    print()
    print(f"จะลบ {len(to_delete)} load cases:")
    for n in sorted(to_delete):
        _, label, name = case_map[n]
        print(f"  #{n}  [{label}]  {name}")

    confirm = input("\nยืนยัน? (y/n): ").strip().lower()
    if confirm not in ("y", "yes"):
        print("ยกเลิก")
        return

    print()
    deleted = 0
    failed = []
    for n in sorted(to_delete):
        try:
            cases.Delete(n)
            print(f"  ลบ #{n}  OK")
            deleted += 1
        except Exception as e:
            print(f"  ลบ #{n}  FAIL  ({e})")
            failed.append(n)

    print()
    print(f"Done! ลบสำเร็จ {deleted}/{len(to_delete)} cases")
    if failed:
        print(f"ล้มเหลว: {failed}")


if __name__ == "__main__":
    main()
    input("\nกด Enter เพื่อปิด...")
