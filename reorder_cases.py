import win32com.client
import win32com.client.dynamic
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

COMB_TYPE_NAME = {0: "ULS", 1: "SLS", 2: "ACC", 3: "FIRE"}

def is_self_weight(name):
    n = name.lower().strip().replace("-", " ").replace("_", " ")
    return n in ("self weight", "selfweight")

def get_combo_type(rc):
    # dynamic.Dispatch resolves .CombinationType via plain IDispatch, without
    # CastTo's gencache-based named-interface generation -- the operation
    # that could crash on a stale win32com gen_py cache.
    try:
        return win32com.client.dynamic.Dispatch(rc).CombinationType
    except Exception:
        return None

def sort_key(info):
    num, type_val, nature, comb_type, name = info
    if type_val == 0:  # Simple Case
        if nature == 0:
            return (0 if is_self_weight(name) else 1, 0, num)
        if nature == 1:
            return (2, 0, num)
        if nature == 2:
            return (3, 0, num)
        return (4, nature, num)
    # Combination (Type 1 or 2)
    return (5, comb_type if comb_type is not None else 99, num)

def group_label(info):
    num, type_val, nature, comb_type, name = info
    if type_val == 0:
        if nature == 0:
            return "SelfWt" if is_self_weight(name) else "DL"
        if nature == 1: return "LL"
        if nature == 2: return "WL"
        return f"Nat{nature}"
    return COMB_TYPE_NAME.get(comb_type, "Combo")

def main():
    try:
        robot = win32com.client.Dispatch("Robot.Application")
    except Exception:
        print("ERROR: Please open Robot Structural Analysis first")
        sys.exit(1)

    cases = robot.Project.Structure.Cases
    case_col = cases.GetAll()

    info_list = []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        comb_type = get_combo_type(rc) if rc.Type in (1, 2) else None
        info_list.append((rc.Number, rc.Type, rc.Nature, comb_type, rc.Name))

    if not info_list:
        print("Project ว่าง")
        return

    sorted_info = sorted(info_list, key=sort_key)
    plan = []  # list of (old_num, new_num, group, name)
    for idx, info in enumerate(sorted_info):
        new_num = idx + 1
        plan.append((info[0], new_num, group_label(info), info[4]))

    # Preview
    print("=== Renumber Preview ===")
    print(f"{'Old':>4}  {'New':>4}  {'Group':<8}  Name")
    print("-" * 70)
    any_changes = False
    for old, new, grp, name in plan:
        mark = "" if old == new else "  *"
        if old != new:
            any_changes = True
        print(f"{old:>4}  {new:>4}  {grp:<8}  {name}{mark}")
    print("-" * 70)

    if not any_changes:
        print("ไม่มีอะไรต้องเปลี่ยน (เรียงถูกอยู่แล้ว)")
        return

    changed_count = sum(1 for old, new, _, _ in plan if old != new)
    print(f"จะ renumber {changed_count} cases (* = เปลี่ยน)")

    # 2-pass renumber: old -> temp (high) -> new
    max_existing = max(info[0] for info in info_list)
    temp_base = max(int(cases.FreeNumber), max_existing) + 100
    print(f"\nPass 1: ย้ายไป temp slots (#{temp_base}+)")

    old_to_temp = {}
    pass1_fail = []
    for idx, (old, new, grp, name) in enumerate(plan):
        if old == new:
            old_to_temp[old] = old  # stays
            continue
        temp = temp_base + idx
        rc = cases.Get(old)
        rc.Number = temp
        if rc.Number != temp:
            print(f"  ! Pass1 FAIL: #{old} -> #{temp}")
            pass1_fail.append(old)
            old_to_temp[old] = old
        else:
            old_to_temp[old] = temp

    print(f"Pass 2: ย้าย temp -> final")
    success = 0
    pass2_fail = []
    for old, new, grp, name in plan:
        if old == new:
            continue
        current = old_to_temp[old]
        if current == new:
            success += 1
            continue
        rc = cases.Get(current)
        rc.Number = new
        if rc.Number != new:
            print(f"  ! Pass2 FAIL: #{current} -> #{new}  [{grp}]  {name}")
            pass2_fail.append((current, new, name))
        else:
            print(f"  #{old} -> #{new}  [{grp}]  {name}")
            success += 1

    print()
    print(f"Done! สำเร็จ {success}/{changed_count}")
    if pass1_fail or pass2_fail:
        print(f"WARNING: มีบาง case ที่ย้ายไม่สำเร็จ ลองรันซ้ำหรือเช็คใน Robot")

if __name__ == "__main__":
    main()
    input("\nกด Enter เพื่อปิด...")
