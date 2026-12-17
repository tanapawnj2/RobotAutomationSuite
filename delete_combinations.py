import win32com.client
import win32com.client.dynamic
import sys
import re

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

COMB_TYPE_NAME = {0: "ULS", 1: "SLS", 2: "ACC", 3: "FIRE"}

def list_combinations(cases):
    case_col = cases.GetAll()
    combos = []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        # Robot 24: Type 0 = Simple Case; 1, 2 = Combination (API-created vs UI-created)
        if rc.Type in (1, 2):
            # dynamic.Dispatch resolves .CombinationType via plain IDispatch,
            # without CastTo's gencache-based named-interface generation --
            # the operation that could crash on a stale win32com gen_py cache.
            try:
                cc = win32com.client.dynamic.Dispatch(rc)
                label = COMB_TYPE_NAME.get(cc.CombinationType, f"?{cc.CombinationType}")
            except Exception:
                label = "?"
            combos.append((rc.Number, label, rc.Name))
    return combos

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
    combos = list_combinations(cases)

    if not combos:
        print("ไม่พบ Load Combinations ใน Project")
        return

    print("=== Load Combinations in Project ===")
    print(f"{'Num':>4}  {'Type':<5}  Name")
    print("-" * 70)
    for num, label, name in combos:
        print(f"{num:>4}  {label:<5}  {name}")
    print("-" * 70)

    valid_nums = [c[0] for c in combos]
    valid_set = set(valid_nums)
    print(f"พบ {len(combos)} combinations (#{min(valid_nums)} - #{max(valid_nums)})")
    print()
    print("รูปแบบที่กรอกได้:  เลขเดียว / 18,20,22 / 18-26 / all / q (ออก)")
    sel = input("ลบเคสไหน: ").strip()

    if sel.lower() in ("q", "quit", "exit", ""):
        print("ยกเลิก")
        return

    to_delete = parse_selection(sel, valid_set)
    if not to_delete:
        print("ไม่พบ combo number ที่ตรงกับที่เลือก")
        return

    combo_map = {c[0]: c for c in combos}
    print()
    print(f"จะลบ {len(to_delete)} combinations:")
    for n in sorted(to_delete):
        _, label, name = combo_map[n]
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
