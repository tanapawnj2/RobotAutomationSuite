import sys
sys.stdout.reconfigure(encoding="utf-8")
import time
import ctypes

import win32com.client
import win32com.client.dynamic
from pywinauto import Desktop, Application
from pywinauto.timings import wait_until

STEEL_DESIGN_LAYOUT = 52
DIALOG_TITLE = "Calculations - ANSI/AISC 360-16"
COMB_TYPE_NAME = {0: "ULS", 1: "SLS", 2: "ACC", 3: "FIRE"}
LABEL_BAR_SECTION = 3  # IRobotLabelType for bar section

user32 = ctypes.WinDLL("user32", use_last_error=True)
VK_F8 = 0x77
KEYEVENTF_KEYUP = 0x0002

def get_combo_type(rc):
    # dynamic.Dispatch resolves .CombinationType via plain IDispatch, without
    # CastTo's gencache-based named-interface generation -- the operation
    # that could crash on a stale win32com gen_py cache.
    try:
        return win32com.client.dynamic.Dispatch(rc).CombinationType
    except Exception:
        return None

def get_section_groups(struct):
    """Return dict {section_name: [bar_nums...]} for all bars in the model."""
    bars = struct.Bars.GetAll()
    sections = {}
    for i in range(1, bars.Count + 1):
        b = bars.Get(i)
        try:
            sec = b.GetLabelName(LABEL_BAR_SECTION)
            if sec:
                sections.setdefault(sec, []).append(b.Number)
        except Exception:
            pass
    return sections

def select_sections(sections):
    """Interactive: show sections, let user pick. Returns list of bar numbers."""
    items = sorted(sections.items())  # sort by name for stable display
    print("\n=== Sections ในโมเดล ===")
    for i, (name, bars) in enumerate(items, 1):
        print(f"  [{i:>2}]  {name:<28}  ({len(bars):>3} bars)")
    print("\nรูปแบบที่กรอกได้: 1,3 / 1-3 / all / q")
    sel = input("เลือก section: ").strip().lower()
    if sel in ("", "q", "quit"):
        return []
    if sel == "all":
        chosen_idx = list(range(1, len(items) + 1))
    else:
        chosen_idx = set()
        for part in sel.split(","):
            part = part.strip()
            if "-" in part:
                try:
                    a, b = part.split("-", 1)
                    for k in range(int(a), int(b) + 1):
                        chosen_idx.add(k)
                except ValueError:
                    pass
            else:
                try:
                    chosen_idx.add(int(part))
                except ValueError:
                    pass
        chosen_idx = sorted(chosen_idx)

    selected_bars = []
    print()
    for idx in chosen_idx:
        if 1 <= idx <= len(items):
            name, bars = items[idx - 1]
            selected_bars.extend(bars)
            print(f"  + {name}  ({len(bars)} bars)")
    return sorted(set(selected_bars))

def classify_combos(cases):
    case_col = cases.GetAll()
    uls, sls = [], []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Type in (1, 2):
            ct = get_combo_type(rc)
            if ct == 0:
                uls.append(rc.Number)
            elif ct == 1:
                sls.append(rc.Number)
    return uls, sls

def nums_to_str(nums):
    return " ".join(str(n) for n in sorted(nums))

def bring_to_front(hwnd):
    user32.keybd_event(0, 0, 0, 0)
    user32.ShowWindow(hwnd, 9)
    user32.BringWindowToTop(hwnd)
    user32.SetForegroundWindow(hwnd)
    time.sleep(0.4)

def send_f8():
    user32.keybd_event(VK_F8, 0, 0, 0)
    time.sleep(0.05)
    user32.keybd_event(VK_F8, 0, KEYEVENTF_KEYUP, 0)

def find_dialog(timeout=5.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        for w in Desktop(backend="win32").windows():
            if w.window_text() == DIALOG_TITLE:
                return w.handle
        time.sleep(0.2)
    return None

RESULT_PREFIX = "ANSI/AISC 360-16 - Member Verification"

def count_result_windows():
    n = 0
    for w in Desktop(backend="win32").windows():
        if w.window_text().startswith(RESULT_PREFIX):
            n += 1
    return n

def wait_for_new_result(initial_count, timeout=180.0):
    """Poll until a NEW result window appears (count > initial_count)."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        if count_result_windows() > initial_count:
            return True
        time.sleep(0.5)
    return False

def open_calc_dialog(robot, attempts=3):
    """Bring Robot to front, send F8, locate the Calculations dialog. Return its hwnd."""
    for i in range(attempts):
        bring_to_front(robot.Window.Handle)
        send_f8()
        time.sleep(0.3)
        hwnd = find_dialog(timeout=4.0)
        if hwnd:
            return hwnd
        time.sleep(0.7)
    return None

def fill_and_run(dlg, members, uls_str=None, sls_str=None):
    """Fill the dialog for the given limit state mode and click Calculations.
    If uls_str is None -> uncheck ULS. Same for sls_str."""
    # Member verification radio + member list
    dlg.child_window(title="&Member verification:", class_name="Button").click()
    time.sleep(0.15)
    dlg.child_window(class_name="Edit", found_index=0).set_edit_text(members)

    # ULS
    uls_chk = dlg.child_window(title="ULS:", class_name="Button")
    want_uls = 1 if uls_str else 0
    if uls_chk.get_check_state() != want_uls:
        uls_chk.click()
        time.sleep(0.15)
    if uls_str:
        dlg.child_window(class_name="Edit", found_index=3).set_edit_text(uls_str)

    # SLS
    sls_chk = dlg.child_window(title="SLS:", class_name="Button")
    want_sls = 1 if sls_str else 0
    if sls_chk.get_check_state() != want_sls:
        sls_chk.click()
        time.sleep(0.25)
    if sls_str:
        for idx in (4, 5, 6):  # Dead / Live / Total
            try:
                dlg.child_window(class_name="Edit", found_index=idx).set_edit_text(sls_str)
            except Exception:
                pass

    # Click Calculations
    time.sleep(0.3)
    dlg.child_window(title="&Calculations", class_name="Button").click()

def main():
    try:
        robot = win32com.client.Dispatch("Robot.Application")
    except Exception:
        print("ERROR: Please open Robot Structural Analysis first")
        sys.exit(1)

    struct = robot.Project.Structure
    cases = struct.Cases
    uls_nums, sls_nums = classify_combos(cases)

    print("=" * 60)
    print(" Auto Steel/Aluminum Member Verification")
    print("=" * 60)
    print(f"\nULS combos: {nums_to_str(uls_nums) or '(none)'}")
    print(f"SLS combos: {nums_to_str(sls_nums) or '(none)'}")

    if not (uls_nums or sls_nums):
        print("\nERROR: ไม่มี Load Combinations ใน Project")
        sys.exit(1)

    # 1. List sections + let user pick (only prompt)
    sections = get_section_groups(struct)
    if not sections:
        print("\nERROR: ไม่พบ bar/section ในโมเดล")
        sys.exit(1)
    member_nums = select_sections(sections)
    if not member_nums:
        print("ไม่ได้เลือก section — ออก")
        sys.exit(0)
    members = " ".join(str(n) for n in member_nums)
    print(f"\nรวม {len(member_nums)} members สำหรับ verify")

    use_uls = bool(uls_nums)
    use_sls = bool(sls_nums)

    # Auto: always run analysis (covers simple cases + combos via superposition)
    print("\nรัน Analysis (ครอบทุก case รวม combos)...")
    try:
        robot.Project.CalcEngine.Calculate()
        print("Analysis เสร็จ ✓")
    except Exception as e:
        print(f"WARNING: analysis error: {e}")

    # Switch to Steel Design layout
    try:
        robot.Project.ViewMngr.CurrentLayout = STEEL_DESIGN_LAYOUT
        print(f"\nสลับไป Steel Design layout ✓")
    except Exception as e:
        print(f"WARNING: layout switch error: {e}")

    # === Single-pass verification: ULS + SLS together ===
    print("\nเปิด Calculations dialog (F8)...")
    dlg_hwnd = open_calc_dialog(robot)
    if not dlg_hwnd:
        print("ERROR: เปิด Calculations dialog ไม่ได้")
        sys.exit(1)
    print(f"พบ dialog ✓  (hwnd={dlg_hwnd})")
    dlg = Application(backend="win32").connect(handle=dlg_hwnd).window(handle=dlg_hwnd)

    uls_str = nums_to_str(uls_nums) if use_uls else None
    sls_str = nums_to_str(sls_nums) if use_sls else None

    try:
        bring_to_front(dlg_hwnd)
        fill_and_run(dlg, members, uls_str=uls_str, sls_str=sls_str)
        print(f"  ✓ Members: {len(member_nums)} bars")
        if uls_str:
            print(f"  ✓ ULS: {uls_str}")
        if sls_str:
            print(f"  ✓ SLS: {sls_str} (Dead/Live/Total)")
        print("  ✓ คลิก Calculations — Robot กำลัง run verification")
    except Exception as e:
        print(f"ERROR during fill: {type(e).__name__}: {e}")
        sys.exit(1)

    print("\nDone!")

if __name__ == "__main__":
    main()
