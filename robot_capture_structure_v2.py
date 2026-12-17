"""AUTOREPORT — Robot captures + calculation book in Word.

Workflow
--------
1. Steel verification of every bar through the RobotOM API; print the ranked
   rows and ask the launcher panel which members go in the book.
2. Run the v1 screen-capture flow (STRUCTURE VIEW + per-case captures).
3. Re-solve steel verification for the chosen members only (ULS).
4. Add the standard tables to Printout Composition if this model lacks them
   (needs the window opened by hand once per model).
5. Export Printout Composition through PrintEngine and assemble the book
   (report_word.build_book) as a new .docx next to the model.

Requirements
------------
    pip install pywin32 pywinauto

Usage
-----
    python robot_capture_structure_v2.py
"""

import sys
import os
import time
import ctypes

# v1 (UI-driven capture, the fallback): the copy next to this script, else the
# original in D:\Onedrive\My Calendar
_V1_DIR = r"D:\Onedrive\My Calendar"
if _V1_DIR not in sys.path:
    sys.path.append(_V1_DIR)
_HERE = os.path.dirname(os.path.abspath(__file__))
if _HERE not in sys.path:
    sys.path.insert(0, _HERE)
try:
    import robot_capture_structure as v1
except ImportError as e:
    print(f"ERROR: ไม่พบ robot_capture_structure.py ที่ {_V1_DIR}")
    print(f"       {e}")
    sys.exit(1)

# Import reorder_cases from this script's directory
_THIS_DIR = os.path.dirname(os.path.abspath(__file__))
if _THIS_DIR not in sys.path:
    sys.path.insert(0, _THIS_DIR)
try:
    import reorder_cases
except ImportError as e:
    print(f"WARNING: ไม่พบ reorder_cases.py ที่ {_THIS_DIR}")
    print(f"         ขั้น reorder จะถูกข้าม")
    reorder_cases = None

import win32com.client
import win32con
import win32api
from pywinauto import Desktop, Application
import pywinauto.keyboard as kb

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ===========================================================================
# Print-to-Word configuration
# ===========================================================================

PRINTOUT_TITLE_PREFIX = "Printout Composition"

STANDARD_ITEMS_TO_ADD = [
    "Data - Sections",
    "Data - Materials",
    "Loads - Cases",
    "Combinations",
    "Reactions ULS: global extremes",
    "Displacements SLS: global extremes",
    "Member Verification",
]

# Win32 ListBox flags / messages for multi-select.
_LBS_MULTIPLESEL = 0x0008
_LBS_EXTENDEDSEL = 0x0800
_LB_SETSEL = 0x0185
_LB_GETSELCOUNT = 0x0190


# ===========================================================================
# Print-to-Word helpers
# ===========================================================================

def _bring_to_front(hwnd):
    u32 = ctypes.WinDLL("user32", use_last_error=True)
    u32.keybd_event(0, 0, 0, 0)  # no-op to bypass foreground lock
    u32.ShowWindow(hwnd, 9)      # SW_RESTORE
    u32.BringWindowToTop(hwnd)
    u32.SetForegroundWindow(hwnd)
    time.sleep(0.4)


def _find_printout_window(timeout=4.0):
    # plain EnumWindows: a window closing mid-scan must not raise (pywinauto's
    # Desktop().windows() does, with InvalidWindowHandle)
    import win32gui
    deadline = time.time() + timeout
    while True:
        hits = []
        win32gui.EnumWindows(
            lambda h, acc: acc.append(h) if (win32gui.IsWindowVisible(h) and
                                             win32gui.GetWindowText(h).startswith(PRINTOUT_TITLE_PREFIX)) else None,
            hits)
        if hits:
            return hits[0]
        if time.time() >= deadline:
            return None
        time.sleep(0.2)


def _wait_for_user_to_open_pc():
    """Robot's custom menu filters synthetic keystrokes, so script cannot open
    Printout Composition itself. Ask the user to open it manually, then verify."""
    print()
    print("┌" + "─" * 58 + "┐")
    print("│  กรุณาเปิด Printout Composition ใน Robot ด้วยมือ          │")
    print("│  วิธีเปิด: กด Alt+F → C  (File menu → Printout Composition)│")
    print("└" + "─" * 58 + "┘")
    import report_ratio
    ans = input("\n" + report_ratio.PC_OPEN_PROMPT + " ").strip().lower()   # launcher: ตกลง=y, ยกเลิก=n
    if ans == "n":
        print("ยกเลิก — script หยุดการทำงาน")
        return None
    # Verify window is actually open
    hwnd = _find_printout_window(timeout=2.0)
    if not hwnd:
        print("\nERROR: ไม่พบ Printout Composition window")
        print("  กรุณาเปิดก่อนแล้วรัน script ใหม่")
        return None
    return hwnd


def _select_tab(dlg, index):
    tab = dlg.child_window(class_name="SysTabControl32")
    tab.select(index)
    time.sleep(0.5)


def _click_button_by_text(dlg, text):
    for b in dlg.descendants(class_name="Button"):
        if b.window_text() == text and b.is_visible():
            b.click()
            return True
    return False


def _multi_select_and_add_standard(dlg):
    """Standard tab → multi-select 7 items → click Add > once."""
    _select_tab(dlg, 0)

    # Find Available items ListBox (the one with items)
    listboxes = [lb for lb in dlg.descendants(class_name="ListBox") if lb.is_visible()]
    available_lb = None
    for lb in listboxes:
        try:
            if lb.item_texts() and len(lb.item_texts()) >= 5:
                available_lb = lb
                break
        except Exception:
            pass
    if not available_lb:
        if not listboxes:
            print("  ! ไม่เจอ ListBox")
            return 0
        available_lb = listboxes[0]

    style = win32api.GetWindowLong(available_lb.handle, win32con.GWL_STYLE)
    is_multi = bool(style & (_LBS_MULTIPLESEL | _LBS_EXTENDEDSEL))
    print(f"  ListBox style: {'MULTI-select' if is_multi else 'single-select'}")

    items = available_lb.item_texts()
    targets = []
    for name in STANDARD_ITEMS_TO_ADD:
        if name in items:
            targets.append((items.index(name), name))
        else:
            print(f"  ! '{name}' not in ListBox — ข้าม")

    if is_multi:
        print(f"  Multi-select {len(targets)} items...")
        for idx, name in targets:
            available_lb.send_message(_LB_SETSEL, True, idx)
            print(f"    + {name} (idx={idx})")
        time.sleep(0.2)
        sel_count = available_lb.send_message(_LB_GETSELCOUNT, 0, 0)
        print(f"  Selected count: {sel_count}")
        if _click_button_by_text(dlg, "Add >"):
            print(f"  ✓ Clicked Add > (one shot)")
        return sel_count
    else:
        print("  Fallback per-item add (single-select listbox)")
        added = 0
        for idx, name in targets:
            available_lb.select(name)
            time.sleep(0.12)
            if _click_button_by_text(dlg, "Add >"):
                added += 1
                print(f"    ✓ Added: {name}")
            time.sleep(0.15)
        return added


# ===========================================================================
# Main
# ===========================================================================

def _ensure_standard_items(robot, rw, required):
    """Items the book still takes from Robot (see report_word.required_items) must be
    in Printout Composition; the API cannot add them, so ask the user to open the
    window (Robot filters synthetic keystrokes) and try the same multi-select."""
    missing = rw.missing_standard_items(robot, required)
    if not missing:
        return
    print("\nPrintout Composition ของโมเดลนี้ยังไม่มี: " + ", ".join(missing))
    dlg_hwnd = _find_printout_window(timeout=0.5) or _wait_for_user_to_open_pc()
    if not dlg_hwnd:
        print("WARNING: ข้ามการเพิ่มตาราง — เล่มจะไม่มีตารางที่ขาด")
        return
    _bring_to_front(dlg_hwnd)
    dlg = Application(backend="win32").connect(handle=dlg_hwnd).window(handle=dlg_hwnd)
    _multi_select_and_add_standard(dlg)
    # Robot stores the added items when the window closes
    time.sleep(1.0)
    if _click_button_by_text(dlg, "Close"):
        for _ in range(25):
            if not _find_printout_window(timeout=0.2):
                break
            time.sleep(0.2)
    time.sleep(1.0)
    still = rw.missing_standard_items(robot, required)
    if still:
        print("WARNING: Printout Composition ยังไม่มี " + ", ".join(still) + " — เล่มนี้จะไม่มีส่วนนั้น")
        print("  แก้ครั้งเดียวต่อโมเดล: เปิด Printout Composition → แท็บ Standard → เลือกรายการนี้ → Add > → Close แล้วเซฟโมเดล")


REST_SECONDS = 2.0      # pause between heavy Robot steps so Robot is never flooded


def _rest(why: str = "") -> None:
    if why:
        print(f"  (พัก {REST_SECONDS:.0f} วินาที ให้ Robot {why})")
    time.sleep(REST_SECONDS)


def main():
    # Allow same debug flags as v1 (so v2 is a drop-in replacement).
    debug_flags = ("--list-attrs", "--probe", "--scan", "--state",
                   "--probe-cases", "--probe-case-switch",
                   "--probe-drawing-case", "--test-case-switch",
                   "--probe-combo", "--probe-combo-items")
    if any(f in sys.argv for f in debug_flags):
        v1.main()
        return
    try:
        sys.stdin.reconfigure(encoding="utf-8")     # Thai text comes back from the launcher panel
    except Exception:
        pass

    import json
    import tempfile
    from datetime import datetime
    import gencache_repair
    import report_ratio as rr
    import report_word as rw

    # v1.connect_to_robot() (อยู่นอกโฟลเดอร์นี้) เรียก gencache.EnsureDispatch ตรงๆ -- โหลด cache ที่
    # สมบูรณ์เข้าโปรเซสก่อน (กู้ได้ถ้าเสีย) แล้ว v1 จะได้ใช้ของที่โหลดไว้แล้ว ไม่ต้องแก้ไฟล์ของ v1
    try:
        gencache_repair.ensure_dispatch("Robot.Application")
    except Exception:
        pass
    robot = v1.connect_to_robot()

    print("=" * 60)
    print(" Phase 1: Ratio of Efficiency (Steel Design ผ่าน API)")
    print("=" * 60)
    uls, sls = rr.combo_lists(robot)
    bars = rr.all_bar_numbers(robot)
    try:
        rows = rr.rank_in_batches(bars, lambda part: rr.run_verification(robot, part, uls))
    except Exception as e:
        print(f"WARNING: คำนวณ Steel ผ่าน API ไม่สำเร็จ ({e}) — ใช้ภาพแคปแทนได้")
        rows = []
    print(f"ตรวจ {len(rows)} member (ULS combinations: {uls})")
    # every mode's answer is contained in this union, so the panel needs nothing else
    shown = {r.member: r for mode in (1, 2, 3) for r in rr.select_members(rows, mode)}
    for r in rr.select_members(list(shown.values()), 3, top_n=len(shown)):
        print(rr.format_row(r))
    info_docx = os.path.join(_THIS_DIR, "report_information.docx")
    for topic in rw.information_topics(info_docx):
        print(rr.format_info_topic(topic))
    answer = input(rr.REPORT_PROMPT + " ").strip()
    if not answer or answer.lower() == "q":
        print("ยกเลิก")
        return
    opts = json.loads(answer)
    members = [int(m) for m in opts.get("members", [])]
    _rest("ก่อนจับภาพ")
    import robot_windows
    robot_windows.wait_until_no_robot_dialogs()     # a message box would swallow the capture keys
    try:
        old = rw.remove_old_captures(robot.Project.PrintEngine.ScreenCaptures)
        if old:
            print(f"ลบภาพเดิมของ AUTOREPORT {len(old)} ภาพ (ภาพอื่นของผู้ใช้ไม่แตะ)")
    except Exception as e:
        print(f"WARNING: ลบภาพเดิมไม่สำเร็จ ({e}) — ถ้า Robot ถามเขียนทับ กรุณาตอบเอง")

    print("\n" + "=" * 60)
    print(" Phase 2: Screen Capture (STRUCTURE VIEW + per-case)")
    print("=" * 60)
    # Record every capture saved in this run: Robot's capture list read later in this
    # same process can come back empty after the old captures were removed.
    made = []
    import robot_capture_api as rca
    try:
        # API only: works whatever the Robot version's toolbar/shortcuts, and whatever
        # window is in front
        made, _failed = rca.capture_all(robot, projection=opts.get("camera"))   # None = user's own camera
    except rca.CaptureApiUnavailable:
        print("Robot เวอร์ชันนี้ไม่มีคำสั่งจับภาพผ่าน API — ใช้วิธีกดหน้าจอแทน (อย่าใช้คอมระหว่างจับภาพ)")
        _fill = v1.fill_capture_dialog

        def _recording_fill(label, *a, **k):
            ok = _fill(label, *a, **k)
            if ok:
                made.append(label)
            return ok
        v1.fill_capture_dialog = _recording_fill

        view = robot.Project.ViewMngr.GetView(1)
        print("\n[step 1/2] STRUCTURE VIEW")
        v1.apply_preset(view, v1.PRESET_STRUCTURE, verbose=True)
        v1.focus_robot_window()
        if v1.fill_capture_dialog(v1.LABEL_NAME):
            print(f"[ok] saved as {v1.LABEL_NAME!r}")
        else:
            print(f"[warn] STRUCTURE VIEW capture failed — continuing with cases")
        print("\n[step 2/2] per-case captures")
        v1.iterate_cases_and_capture(robot)
    _rest("หลังจับภาพ")

    print("\n" + "=" * 60)
    print(" Phase 3: Member Verification เฉพาะ member ที่เลือก")
    print("=" * 60)
    # The export prints whatever was solved last. With no member chosen, still re-solve
    # one bar so the full ranking run (possibly thousands of members) is not exported;
    # build_book then drops the Member Verification block.
    try:
        final = rr.run_verification(robot, members or bars[:1], uls)
    except Exception as e:
        print(f"WARNING: คำนวณ Member Verification ผ่าน API ไม่สำเร็จ ({e}) — เล่มจะไม่มีส่วนนี้")
        final, members = [], []
    table_rows = rr.select_members(final, 3, top_n=len(final)) if members else []
    print("Member Verification: " + (", ".join(str(r.member) for r in table_rows) or "(ไม่มี)"))

    _rest("หลังคำนวณ Member Verification")

    data_tables = None
    try:
        import report_data as rd
        print("กำลังอ่านข้อมูลหน้าตัด วัสดุ load case และค่าสูงสุดจาก Robot (อ่านอย่างเดียว)...")
        data_tables = rd.read_data_tables(robot)
    except Exception as e:
        print(f"WARNING: อ่านข้อมูลตารางจาก Robot ไม่สำเร็จ ({e}) — ใช้ตารางของ Robot แทน")
    _ensure_standard_items(robot, rw, rw.required_items(bool(table_rows), data_tables is not None))
    _rest("ก่อนส่งออก report")
    robot_windows.wait_until_no_robot_dialogs()

    print("\n" + "=" * 60)
    print(" Phase 4: ส่งออกจาก Robot และประกอบเล่ม")
    print("=" * 60)
    rtd = robot.Project.FileName or ""
    project = os.path.splitext(os.path.basename(rtd))[0] if rtd else (robot.Project.Name or "Robot")
    rtf = os.path.join(tempfile.mkdtemp(prefix="autoreport_"), "robot_report.rtf")
    print("กำลังส่งออก report จาก Robot (ขึ้นกับจำนวนภาพ ประมาณ 1 นาที)...")
    sc = robot.Project.PrintEngine.ScreenCaptures
    captures = rw.autoreport_captures(made + [sc.Get(i) for i in range(1, sc.Count + 1)])
    added = rw.export_robot_report(robot, rtf, captures)
    print(f"ใส่ภาพที่จับ {len(added)} ภาพ + รายการใน Printout Composition {len(rw.organizer_titles(robot))} รายการ")
    item_titles = rw.organizer_titles(robot) + added
    cover_title = opts.get("title", rw.COVER_TITLE)                   # "" = no title on the cover
    out = rw.output_path(rtd, project, cover_title)                     # "<model> - <cover title>.docx"
    print("กำลังประกอบเล่มใน Word...")
    rw.build_book(rtf, out, template_docx=os.path.join(_THIS_DIR, "report_template.docx"),
                  title=cover_title, project=project,
                  item_titles=item_titles, rows=table_rows,
                  analysis=opts.get("analysis", ""), summary=opts.get("summary", ""),
                  ratio_image=opts.get("ratio_image") or None, data_tables=data_tables,
                  information_docx=info_docx if opts.get("information") else None,
                  information_rows=opts.get("information") if isinstance(opts.get("information"), list) else None,
                  author=opts.get("author", ""), address=opts.get("address", ""),
                  cover_author=opts.get("cover_author", rw.COVER_AUTHOR))   # "" = no Author line
    print(f"\n✔ บันทึกเล่มแล้ว: {out}")
    os.startfile(out)


if __name__ == "__main__":
    main()
