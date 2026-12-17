import win32com.client
import win32com.client.dynamic
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

def get_factor(name):
    while True:
        try:
            val = input(f"Factor {name}: ").strip()
            if val == "":
                print("กรุณากรอกตัวเลข")
                continue
            return float(val)
        except ValueError:
            print("กรุณากรอกตัวเลขเท่านั้น")

def get_combo_type():
    # IRobotCombinationType (Robot 24): 0=ULS, 1=SLS, 2=ACC
    while True:
        val = input("Combination Type (0=ULS, 1=SLS): ").strip()
        if val in ["0", "1"]:
            return int(val)
        print("กรุณากรอก 0 หรือ 1 เท่านั้น")

def factor_str(factor):
    if factor == 1.0:
        return ""
    if factor == int(factor):
        return str(int(factor))
    return str(factor)

def plan_round(DL_FACTOR, LL_FACTOR, WL_FACTOR, EQ_FACTOR, wl_cases, eq_cases):
    """One round of factors -> [(name, wind case | None, seismic case | None)].
    Wind and seismic cases are applied one at a time (one combo per case); a factor
    of 0, or no cases of that kind, leaves that load out."""
    winds = [(n, nm) for n, nm in wl_cases] if WL_FACTOR != 0 and wl_cases else [None]
    quakes = [(n, nm) for n, nm in eq_cases] if EQ_FACTOR != 0 and eq_cases else [None]
    out = []
    for w in winds:
        for e in quakes:
            parts = []
            if DL_FACTOR != 0: parts.append(f"{factor_str(DL_FACTOR)}DL")
            if LL_FACTOR != 0: parts.append(f"{factor_str(LL_FACTOR)}LL")
            if w: parts.append(f"{factor_str(WL_FACTOR)}({w[1]})")
            if e: parts.append(f"{factor_str(EQ_FACTOR)}({e[1]})")
            out.append(("+".join(parts), w[0] if w else None, e[0] if e else None))
    return out


def cleanup_test_cases(cases):
    case_col = cases.GetAll()
    to_delete = []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Name.startswith("TEST"):
            to_delete.append(rc.Number)
    for num in to_delete:
        cases.Delete(num)

def create_combo(cases, combo_num, name, dl_nums, ll_nums, wl_num,
                 DL_FACTOR, LL_FACTOR, WL_FACTOR, COMBO_TYPE, eq_num=None, EQ_FACTOR=0.0):
    # COMBO_TYPE is IRobotCombinationType: 0=ULS, 1=SLS, 2=ACC
    cases.CreateCombination(combo_num, name, COMBO_TYPE, 0, 0)
    # A freshly created combo comes back from cases.Get() typed as the base
    # IRobotCase interface (no .CaseFactors) until re-wrapped as
    # IRobotCaseCombination. win32com.client.CastTo() does that too, but it
    # internally calls gencache's on-demand module generation for the named
    # interface -- exactly the operation that kept crashing on a stale
    # gen_py cache. dynamic.Dispatch() resolves .CaseFactors via plain
    # IDispatch instead, sidestepping gencache (and that failure mode)
    # entirely.
    combo = win32com.client.dynamic.Dispatch(cases.Get(combo_num))
    cf_server = combo.CaseFactors
    if DL_FACTOR != 0:
        for dl in dl_nums:
            cf_server.New(dl, float(DL_FACTOR))
    if LL_FACTOR != 0:
        for ll in ll_nums:
            cf_server.New(ll, float(LL_FACTOR))
    if WL_FACTOR != 0 and wl_num is not None:
        cf_server.New(wl_num, float(WL_FACTOR))
    if EQ_FACTOR != 0 and eq_num is not None:
        cf_server.New(eq_num, float(EQ_FACTOR))
    type_str = "ULS" if COMBO_TYPE == 0 else "SLS"
    print(f"Created Combo {combo_num}: {name} [{type_str}]")

def auto_create_combinations():
    try:
        robot = win32com.client.dynamic.Dispatch("Robot.Application")
    except Exception:
        print("ERROR: Please open Robot Structural Analysis first")
        sys.exit()

    cases = robot.Project.Structure.Cases
    cleanup_test_cases(cases)
    case_col = cases.GetAll()

    dl_nums, ll_nums = [], []
    wl_nums, wl_names = [], []
    eq_nums, eq_names = [], []
    max_num = 0

    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Number > max_num:
            max_num = rc.Number
        # Robot 24: Type 0 = Simple Case, 2 = Combination — process only simple cases
        if rc.Type != 0:
            continue
        n = rc.Nature
        if n == 0:
            dl_nums.append(rc.Number)
        elif n == 1:
            ll_nums.append(rc.Number)
        elif n == 2:
            wl_nums.append(rc.Number)
            wl_names.append(rc.Name)
        elif n == 6:                                   # seismic
            eq_nums.append(rc.Number)
            eq_names.append(rc.Name)

    if not dl_nums:
        print("ERROR: No Dead Load Cases found")
        sys.exit()

    print(f"\nDetected Cases:")
    print(f"  Dead Load : {len(dl_nums)} Cases {dl_nums}")
    print(f"  Live Load : {len(ll_nums)} Cases {ll_nums}")
    print(f"  Wind Load : {len(wl_nums)} Cases {wl_names}")
    print(f"  Seismic Load : {len(eq_nums)} Cases {eq_names}")
    print("-" * 50)

    total_created = 0
    round_num = 0

    while True:
        round_num += 1
        print(f"\n========== Round {round_num} ==========")
        print("กรอก Load Factors (กรอก 0 = ไม่ใช้ Load นั้น):")
        DL_FACTOR = get_factor("Dead Load")

        if ll_nums:
            LL_FACTOR = get_factor("Live Load")
        else:
            LL_FACTOR = 0.0
            print("Live Load: ไม่พบ Cases -> LL_FACTOR = 0.0")

        if wl_nums:
            WL_FACTOR = get_factor("Wind Load")
        else:
            WL_FACTOR = 0.0
            print("Wind Load: ไม่พบ Cases -> WL_FACTOR = 0.0")

        if eq_nums:
            EQ_FACTOR = get_factor("Seismic Load")
        else:
            EQ_FACTOR = 0.0
            print("Seismic Load: ไม่พบ Cases -> EQ_FACTOR = 0.0")

        COMBO_TYPE = get_combo_type()

        # Recompute combo_num from latest case state (handles combos added in prior rounds)
        case_col_now = cases.GetAll()
        max_num_now = 0
        for i in range(1, case_col_now.Count + 1):
            rc = case_col_now.Get(i)
            if rc.Number > max_num_now:
                max_num_now = rc.Number
        combo_num = max_num_now + 1

        print("-" * 50)
        print(f"Starting combo from Case: {combo_num}")
        print("-" * 50)
        created = 0

        for name, wl_num, eq_num in plan_round(DL_FACTOR, LL_FACTOR, WL_FACTOR, EQ_FACTOR,
                                               list(zip(wl_nums, wl_names)),
                                               list(zip(eq_nums, eq_names))):
            if not name:
                print("ทุก Factor เป็น 0 — ไม่สร้าง Combination")
                continue
            create_combo(cases, combo_num, name, dl_nums, ll_nums, wl_num,
                         DL_FACTOR, LL_FACTOR, WL_FACTOR, COMBO_TYPE, eq_num, EQ_FACTOR)
            combo_num += 1
            created += 1

        total_created += created
        print("-" * 50)
        print(f"Round {round_num} เสร็จ: สร้าง {created} combinations  (รวมทั้งหมด {total_created})")

        ans = input("\nทำซ้ำอีกไหม? (y/n) [n]: ").strip().lower()
        if ans not in ("y", "yes"):
            break

    print("=" * 50)
    print(f"Summary: รวมสร้าง {total_created} combinations ใน {round_num} round(s)")
    input("\nกด Enter เพื่อปิด...")

if __name__ == "__main__":
    auto_create_combinations()