"""
Robot Structural Analysis - Display setup + built-in Screen Capture.

What it does
------------
1. Attaches to a running Robot Structural Analysis instance (Robot must be
   open with the target .rtd file).
2. Sets the current view's Display Attributes:
       ON  : Section shape, Section - legend by colors
       OFF : Load symbols, Load values, Panel interiors
3. Stores this configuration under the display label "STRUCTURE".
4. Brings the Robot window to foreground and sends Ctrl+Alt+Q
   (Robot's built-in Screen Capture). The captured view is added to
   Printout Composition automatically.

Requirements
------------
    pip install pywin32

Usage
-----
    python robot_capture_structure.py
    python robot_capture_structure.py --list-attrs    # dump all I_VDA_* names
"""

import sys
import time
import ctypes
from ctypes import wintypes

import pythoncom
import win32com.client
from win32com.client import gencache
import win32gui
import win32con


LABEL_NAME = "STRUCTURE VIEW"

# ParamsDisplay attribute IDs (discovered via --state on Robot 24.0).
# Each entry: (id, on/off, comment).
PRESET_STRUCTURE = [
    (14,  1, "Section shape"),
    (12,  1, "Section - legend by colors"),
    (68,  0, "Load symbols (sub 1)"),
    (69,  0, "Load symbols (sub 2)"),
    (70,  0, "Load symbols (sub 3)"),
    (117, 0, "Load symbols (master)"),
    (18,  0, "Load values"),
    (34,  0, "Panel interiors (sub 1)"),
    (87,  0, "Panel interiors (sub 2)"),
    (88,  0, "Panel interiors (sub 3)"),
]

# Dead / Live / other non-Wind cases: loads + panel interiors visible,
# section shape & legend hidden.
PRESET_NON_WIND = [
    (14,  0, "Section shape"),
    (12,  0, "Section - legend by colors"),
    (68,  1, "Load symbols (sub 1)"),
    (69,  1, "Load symbols (sub 2)"),
    (70,  1, "Load symbols (sub 3)"),
    (117, 1, "Load symbols (master)"),
    (18,  1, "Load values"),
    (34,  1, "Panel interiors (sub 1)"),
    (87,  1, "Panel interiors (sub 2)"),
    (88,  1, "Panel interiors (sub 3)"),
]

# Wind cases: same as non-Wind but Load values OFF (arrows shown without
# numeric labels — wind pressure maps read better that way).
PRESET_WIND = [
    (14,  0, "Section shape"),
    (12,  0, "Section - legend by colors"),
    (68,  1, "Load symbols (sub 1)"),
    (69,  1, "Load symbols (sub 2)"),
    (70,  1, "Load symbols (sub 3)"),
    (117, 1, "Load symbols (master)"),
    (18,  0, "Load values"),
    (34,  1, "Panel interiors (sub 1)"),
    (87,  1, "Panel interiors (sub 2)"),
    (88,  1, "Panel interiors (sub 3)"),
]

# IRobotCaseNature enum values (confirmed via --probe-cases).
NATURE_PERMANENT   = 0   # Self weight, dead loads
NATURE_EXPLOITATION = 1  # Live loads
NATURE_WIND         = 2

# IRobotCaseType — 0 = simple case (Type != 0 means combination/mobile/etc.).
TYPE_SIMPLE = 0


def connect_to_robot():
    import gencache_repair
    try:
        # EnsureDispatch generates the Python wrapper and populates constants.
        # gencache_repair.ensure_dispatch also recovers a corrupt gen_py cache.
        robot = gencache_repair.ensure_dispatch("Robot.Application")
    except pythoncom.com_error as e:
        sys.exit(f"[ERROR] Cannot connect to Robot via COM: {e}\n"
                 f"        Make sure Robot Structural Analysis is running.")
    return robot


def list_attrs():
    consts = win32com.client.constants
    all_names = sorted(n for n in dir(consts) if not n.startswith("_"))
    if not all_names:
        print("No constants exposed by win32com. The TLB may not declare named "
              "enums. Will need to use raw integers — try --scan instead.")
        return

    keywords = ["VDE", "VDA", "VD_", "DISP", "BAR_SECTION", "BAR_SHAPE",
                "SECTION_LEGEND", "LOAD_SYM", "LOAD_VAL", "LOADS",
                "PANEL_INTER", "PANEL_FILL", "LEGEND", "DIAGRAM"]

    matches = [n for n in all_names
               if any(k in n.upper() for k in keywords)]
    if not matches:
        print(f"No matching constants found. Total constants: {len(all_names)}")
        print("First 50 constant names:")
        for n in all_names[:50]:
            print(f"  {n}")
        return

    print(f"Matching constants ({len(matches)}):")
    for n in matches:
        try:
            print(f"  {n} = {getattr(consts, n)}")
        except Exception:
            print(f"  {n} = ?")


def state(robot, lo=1, hi=300):
    """Print which ParamsDisplay attribute IDs are currently ON.

    Workflow:
      1) In Robot, open View Attributes (Ctrl+D) and turn ON only ONE checkbox
         (e.g. just "Section shape"). Apply.
      2) Run this. The single ID printed = that attribute's integer value.
      3) Repeat for each attribute you need.
    """
    view = robot.Project.ViewMngr.GetView(1)
    pd = view.ParamsDisplay

    on_ids = []
    errors = 0
    for i in range(lo, hi + 1):
        try:
            if bool(pd.IsOn(i)):
                on_ids.append(i)
        except Exception:
            errors += 1
    print(f"ParamsDisplay: ON in range {lo}..{hi}:")
    for i in on_ids:
        print(f"  {i}")
    if not on_ids:
        print("  (none)")
    if errors:
        print(f"  ({errors} invalid IDs ignored)")


def scan(robot):
    """Toggle ParamsDisplay attributes 1..80 to discover what each does.

    Sets value 1 (on), waits for user confirmation, then 0 (off).
    Lets you visually identify which integer maps to which attribute.
    """
    view = robot.Project.ViewMngr.GetView(1)
    pd = view.ParamsDisplay

    start = int(input("Start integer (e.g. 1): ").strip() or "1")
    end = int(input("End integer (e.g. 80): ").strip() or "80")

    for i in range(start, end + 1):
        try:
            was_on = bool(pd.IsOn(i))
        except Exception as e:
            print(f"  {i}: IsOn raised {e}")
            continue
        try:
            pd.Set(i, 1 if not was_on else 0)
            view.Redraw()
        except Exception as e:
            print(f"  {i}: Set raised {e}")
            continue
        ans = input(f"  {i}: toggled (was {'ON' if was_on else 'OFF'}). "
                    f"What attribute is this? "
                    f"[Enter=skip, q=quit, name=record]: ").strip()
        # Restore original state.
        try:
            pd.Set(i, 1 if was_on else 0)
            view.Redraw()
        except Exception:
            pass
        if ans.lower() == "q":
            break
        if ans:
            print(f"      >>> {i} = {ans}")


def probe_combo_items(robot):
    """For every unique ComboBox in Robot's toolbar area, query its items
    via CB_GETCOUNT/CB_GETLBTEXT. The case-selector combobox will contain
    items like 'Self Weight', 'DL2', 'WIND1'."""
    main = _find_robot_main()
    if not main:
        print("[error] Robot main not found")
        return

    # CB_* messages
    CB_GETCOUNT = 0x0146
    CB_GETLBTEXT = 0x0148
    CB_GETLBTEXTLEN = 0x0149
    CB_GETCURSEL = 0x0147

    seen = set()
    found = []

    def collect(parent):
        children = []
        try:
            win32gui.EnumChildWindows(parent,
                                      lambda h, _: children.append(h) or True,
                                      None)
        except Exception:
            return
        for h in children:
            if h in seen:
                continue
            seen.add(h)
            try:
                cls = win32gui.GetClassName(h)
                if cls == "ComboBox":
                    rect = win32gui.GetWindowRect(h)
                    # only toolbar/top area
                    if rect[1] < 250:
                        found.append((h, rect))
            except Exception:
                pass
            collect(h)

    collect(main)

    user32 = ctypes.windll.user32
    # Configure SendMessageW for 64-bit lParam (pointer-sized).
    user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                                    wintypes.WPARAM, wintypes.LPARAM]
    user32.SendMessageW.restype = wintypes.LPARAM

    print(f"\nUnique top-area ComboBoxes: {len(found)}")
    for h, rect in found:
        count = user32.SendMessageW(h, CB_GETCOUNT, 0, 0)
        cur = user32.SendMessageW(h, CB_GETCURSEL, 0, 0)
        print(f"\n  combo {h:#x} pos={rect} count={count} cursel={cur}")
        if count <= 0 or count > 100:
            continue
        for i in range(min(count, 15)):
            length = user32.SendMessageW(h, CB_GETLBTEXTLEN, i, 0)
            if length < 0 or length > 500:
                continue
            buf = ctypes.create_unicode_buffer(length + 2)
            user32.SendMessageW(h, CB_GETLBTEXT, i, ctypes.addressof(buf))
            print(f"    [{i}] {buf.value!r}")


def probe_combo(robot):
    """Hunt for the case-selector ComboBox in Robot's toolbar. Lists every
    ComboBox child window of Robot's main frame with its current text and
    position, so we can identify which one holds the case selection."""
    main = _find_robot_main()
    if not main:
        print("[error] Robot main window not found")
        return
    print(f"Robot main = {main:#x}, "
          f"title = {win32gui.GetWindowText(main)!r}")

    rows = []

    def walk(parent, depth=0):
        children = []
        try:
            win32gui.EnumChildWindows(parent,
                                      lambda h, _: children.append(h) or True,
                                      None)
        except Exception:
            return
        for h in children:
            try:
                cls = win32gui.GetClassName(h)
                text = win32gui.GetWindowText(h)
                rect = win32gui.GetWindowRect(h)
            except Exception:
                continue
            cls_l = cls.lower()
            looks_combo = "combo" in cls_l
            case_text = any(s in text for s in
                            ("Self Weight", "Live", "Dead", "Wind",
                             "DL", "LL", "Case"))
            if looks_combo or case_text:
                rows.append((depth, h, cls, text, rect))
            walk(h, depth + 1)

    walk(main)

    print(f"\nFound {len(rows)} candidate(s):")
    for depth, h, cls, text, rect in rows:
        l, t, r, b = rect
        indent = "  " * depth
        print(f"{indent}{h:#x} class={cls!r:30} text={text!r} "
              f"pos=({l},{t},{r},{b}) size=({r - l}x{b - t})")


def test_case_switch(robot):
    """Definitively test whether view.Selection.Set actually changes the
    drawn case. Picks a case different from the currently displayed one,
    sets it, prints view.Title after each refresh attempt."""
    view = robot.Project.ViewMngr.GetView(1)
    initial_title = view.Title
    print(f"Initial title: {initial_title!r}")

    # Find a case whose number is NOT in the current title.
    cases = robot.Project.Structure.Cases.GetAll()
    test_case = None
    for i in range(1, cases.Count + 1):
        c = cases.Get(i)
        if c.Type != TYPE_SIMPLE:
            continue
        if f"Cases: {c.Number} " not in initial_title:
            test_case = c.Number
            test_name = c.Name
            break

    if test_case is None:
        print("[error] no non-current case found")
        return
    print(f"Target: switch to case #{test_case} ({test_name!r})")

    case_ot = view.Selection.CaseCmpnt
    print(f"\ncase_ot (CaseCmpnt) = {case_ot}")

    sel = robot.Project.Structure.Selections.Create(case_ot)
    sel.AddOne(test_case)
    print(f"built selection: ToText={sel.ToText()!r}")

    view.Selection.Set(case_ot, sel)
    print(f"  after Set:                 title={view.Title!r}")

    view.Redraw(False)
    time.sleep(0.3)
    print(f"  after Redraw(False):       title={view.Title!r}")

    view.Redraw(True)
    time.sleep(0.3)
    print(f"  after Redraw(True):        title={view.Title!r}")

    try:
        robot.Project.ViewMngr.Refresh()
    except Exception as e:
        print(f"  ViewMngr.Refresh() failed: {e}")
    time.sleep(0.5)
    print(f"  after ViewMngr.Refresh():  title={view.Title!r}")

    # Try writing to ParamsBarMap.CurrentResult directly.
    print(f"\n[attempt B] view.ParamsBarMap.CurrentResult = {test_case}")
    try:
        view.ParamsBarMap.CurrentResult = test_case
        view.Redraw(True)
        time.sleep(0.5)
        print(f"  after assign: title={view.Title!r}, "
              f"CurrentResult={view.ParamsBarMap.CurrentResult}")
    except Exception as e:
        print(f"  assign failed: {e}")


def probe_drawing_case(robot):
    """Drawing case is NOT in view.Selection. Hunt for where it actually
    lives — probably some integer property whose value matches the case
    shown in the title ('Cases: 3' means we should see the number 3
    somewhere)."""
    def dump(label, obj):
        print(f"\n=== {label} :: {type(obj).__name__} ===")
        for n in sorted(dir(obj)):
            if n.startswith("_") or n in ("CLSID", "coclass_clsid"):
                continue
            print(f"  {n}")

    view = robot.Project.ViewMngr.GetView(1)
    print(f"view.Title = {view.Title!r}")
    print(f"view.Type = {view.Type!r}")
    print(f"view.IsLocal = {view.IsLocal!r}")
    print(f"view.UserControl = {view.UserControl!r}")
    print(f"view.Projection = {view.Projection!r}")

    print(f"\nview.ParamsBarMap.CurrentResult = "
          f"{view.ParamsBarMap.CurrentResult!r}")
    print(f"view.ParamsFeMap.CurrentResult = "
          f"{view.ParamsFeMap.CurrentResult!r}")

    print(f"\nrobot.Project.ActiveModel = {robot.Project.ActiveModel!r}")
    print(f"robot.Project.Type = {robot.Project.Type!r}")

    # Modes on Selection
    try:
        modes = view.Selection.Modes
        dump("view.Selection.Modes", modes)
    except Exception as e:
        print(f"  view.Selection.Modes -> {e}")

    # Look at CalcEngine — could have a "current case" handle.
    try:
        ce = robot.Project.CalcEngine
        dump("robot.Project.CalcEngine", ce)
    except Exception as e:
        print(f"  CalcEngine -> {e}")

    # Try setting Selection then reading back, with assorted refresh tries.
    print("\n--- experiment: set selection to case 1, observe ---")
    case_ot = view.Selection.CaseCmpnt
    sel = robot.Project.Structure.Selections.Create(case_ot)
    sel.AddOne(1)
    print(f"  built selection: ToText={sel.ToText()!r} Count={sel.Count}")
    view.Selection.Set(case_ot, sel)

    after = view.Selection.Get(case_ot)
    print(f"  view.Selection.Get({case_ot}).ToText() after Set = "
          f"{after.ToText()!r}")

    # Try every Refresh path we have.
    for label, fn in (
        ("view.Redraw(False)", lambda: view.Redraw(False)),
        ("view.Redraw(True)",  lambda: view.Redraw(True)),
        ("ViewMngr.Refresh()", lambda: robot.Project.ViewMngr.Refresh()),
    ):
        try:
            fn()
            print(f"  {label} ok")
        except Exception as e:
            print(f"  {label} -> {e}")

    print(f"\n  view.Title now = {view.Title!r}")


def probe_case_switch(robot):
    """Hunt for the API that controls which case is currently DRAWN
    in the view (separate from view.Selection)."""
    def dump(label, obj):
        print(f"\n=== {label} :: {type(obj).__name__} ===")
        for n in sorted(dir(obj)):
            if n.startswith("_") or n in ("CLSID", "coclass_clsid"):
                continue
            print(f"  {n}")

    view = robot.Project.ViewMngr.GetView(1)

    # CurrentResult on Bar/Fe map params — possibly the case-selector.
    for attr in ("ParamsBarMap", "ParamsFeMap"):
        try:
            params = getattr(view, attr)
            cr = params.CurrentResult
            dump(f"view.{attr}.CurrentResult", cr)
            for prop in ("Case", "CaseNumber", "Number"):
                try:
                    print(f"  .{prop} = {getattr(cr, prop)!r}")
                except Exception as e:
                    print(f"  .{prop} -> {e}")
        except Exception as e:
            print(f"  view.{attr}.CurrentResult -> {e}")

    # Inspect the case selection currently held by the view.
    try:
        case_ot = view.Selection.CaseCmpnt
        print(f"\n  view.Selection.CaseCmpnt = {case_ot}")
        sel = view.Selection.Get(case_ot)
        print(f"  view.Selection.Get({case_ot}) -> {type(sel).__name__}")
        if hasattr(sel, "ToText"):
            try:
                print(f"  .ToText() = {sel.ToText()!r}")
            except TypeError:
                # ToText may require args
                pass
        if not isinstance(sel, int):
            dump(f"view.Selection.Get({case_ot})", sel)
    except Exception as e:
        print(f"  view.Selection.Get -> {e}")

    # Inspect Structure.Selections to know what we get from Create().
    try:
        sels = robot.Project.Structure.Selections
        dump("Structure.Selections", sels)
        s = sels.Create(view.Selection.CaseCmpnt)
        dump("Structure.Selections.Create(case_ot)", s)
    except Exception as e:
        print(f"  Structure.Selections -> {e}")


def probe_cases(robot):
    """Dump the Cases API and list every load case with its key properties."""
    def dump(label, obj):
        print(f"\n=== {label} :: {type(obj).__name__} ===")
        for n in sorted(dir(obj)):
            if n.startswith("_") or n in ("CLSID", "coclass_clsid"):
                continue
            print(f"  {n}")

    structure = robot.Project.Structure
    dump("robot.Project.Structure", structure)

    cases = structure.Cases
    dump("Structure.Cases", cases)

    coll = None
    try:
        coll = cases.GetAll()
        dump("Cases.GetAll()", coll)
        try:
            print(f"  GetAll().Count = {coll.Count}")
        except Exception as e:
            print(f"  GetAll().Count -> {e}")
    except Exception as e:
        print(f"  Cases.GetAll() -> {e}")

    try:
        if coll is not None and hasattr(coll, "Count") and coll.Count > 0:
            c1 = coll.Get(1)
        else:
            c1 = cases.Get(1)
        dump("first case", c1)
        for prop in ("Name", "Number", "Type", "Nature", "AnalizeType"):
            try:
                print(f"  .{prop} = {getattr(c1, prop)!r}")
            except Exception as e:
                print(f"  .{prop} -> {e}")
    except Exception as e:
        print(f"  first case -> {e}")

    print("\n=== All cases ===")
    try:
        upper = cases.FreeNumber
        print(f"  FreeNumber = {upper}")
    except Exception as e:
        upper = None
        print(f"  FreeNumber -> {e}")

    if coll is not None and hasattr(coll, "Count"):
        for i in range(1, coll.Count + 1):
            try:
                c = coll.Get(i)
                print(f"  [{i}] Number={c.Number}, Name={c.Name!r}, "
                      f"Type={c.Type}, Nature={getattr(c, 'Nature', '?')}")
            except Exception as e:
                print(f"  [{i}] error - {e}")
    elif upper is not None:
        for num in range(1, upper):
            try:
                if not cases.Exist(num):
                    continue
                c = cases.Get(num)
                print(f"  #{num}: Name={c.Name!r}, Type={c.Type}, "
                      f"Nature={getattr(c, 'Nature', '?')}")
            except Exception as e:
                print(f"  #{num}: error - {e}")

    # Look for how to switch the view's displayed case.
    print(f"\n=== Possible APIs to switch current case ===")
    for member in ("SelectCase", "SetCurrentCase", "CurrentCase",
                   "SetCase", "Current"):
        if hasattr(cases, member):
            print(f"  Cases.{member} exists")

    try:
        sel = robot.Project.ViewMngr.GetView(1).Selection
        dump("view.Selection", sel)
    except Exception as e:
        print(f"  view.Selection -> {e}")


def probe(robot):
    """Dump methods/properties of key Robot OM objects to find the right API."""
    def dump(label, obj):
        print(f"\n=== {label} :: {type(obj).__name__} ===")
        for name in sorted(dir(obj)):
            if name.startswith("_") or name in ("CLSID", "coclass_clsid"):
                continue
            print(f"  {name}")

    dump("robot", robot)
    dump("robot.Project", robot.Project)
    vm = robot.Project.ViewMngr
    dump("robot.Project.ViewMngr", vm)

    try:
        print(f"\n  ViewMngr.ViewCount = {vm.ViewCount}")
    except Exception as e:
        print(f"  ViewMngr.ViewCount -> {e}")

    try:
        cl = vm.CurrentLayout
        dump("ViewMngr.CurrentLayout", cl)
    except Exception as e:
        print(f"  ViewMngr.CurrentLayout -> {e}")

    # GetView likely takes a view-kind enum, not a 0-based index.
    print("\n--- probing ViewMngr.GetView(n) for n in 0..10 ---")
    for n in range(0, 11):
        try:
            v = vm.GetView(n)
            if v is None:
                continue
            print(f"  GetView({n}) returned {type(v).__name__}")
            dump(f"ViewMngr.GetView({n})", v)
            for child in ("Display", "Attributes", "DisplayAttr",
                          "ViewAttr", "ViewAttribs", "Settings"):
                if hasattr(v, child):
                    try:
                        dump(f"ViewMngr.GetView({n}).{child}",
                             getattr(v, child))
                    except Exception as e:
                        print(f"    .{child} -> {e}")
            break
        except Exception as e:
            # Print only first error to keep output readable.
            if n == 0:
                print(f"  GetView(0) raised: {e}")

    # Drill into the view's Params* sub-objects and PrintEngine.ScreenCaptures.
    try:
        view = vm.GetView(1)
        for member in ("ParamsDisplay", "ParamsBarMap", "ParamsDiagram",
                       "ParamsFeMap", "ParamsPanelCut"):
            try:
                sub = getattr(view, member)
                dump(f"view.{member}", sub)
            except Exception as e:
                print(f"  view.{member} -> {e}")
    except Exception as e:
        print(f"  could not drill into view: {e}")

    try:
        sc = robot.Project.PrintEngine.ScreenCaptures
        dump("PrintEngine.ScreenCaptures", sc)
    except Exception as e:
        print(f"  PrintEngine.ScreenCaptures -> {e}")


def apply_preset(view, preset, verbose=False):
    """Apply a list of (id, value, comment) tuples to view.ParamsDisplay."""
    pd = view.ParamsDisplay
    for attr_id, value, label in preset:
        try:
            pd.Set(attr_id, value)
            if verbose:
                print(f"  Set({attr_id:3d}, {value}) -> {label}")
        except Exception as e:
            print(f"  [warn] Set({attr_id}, {value}) failed: {e}")
    view.Redraw(False)


import re

# Robot OM does not expose the "drawing case" via COM (view.Selection.Set
# updates a logical selection only; the visible case stays unchanged).
# We change it by manipulating the case-selector ComboBox in Robot's toolbar
# — exactly the path Robot uses when the user clicks the dropdown.

_CASE_COMBO_CACHE = [None]

def _user32_send_setup():
    u = ctypes.windll.user32
    u.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                               wintypes.WPARAM, wintypes.LPARAM]
    u.SendMessageW.restype = wintypes.LPARAM
    return u


CB_GETCOUNT     = 0x0146
CB_GETCURSEL    = 0x0147
CB_GETLBTEXT    = 0x0148
CB_GETLBTEXTLEN = 0x0149
CB_SETCURSEL    = 0x014E
WM_COMMAND      = 0x0111
CBN_SELCHANGE   = 1
CBN_CLOSEUP     = 8
CBN_SELENDOK    = 9


def _find_case_combobox():
    """Find Robot's case-selector combobox in the toolbar by matching the
    expected item format 'N : <case name>'. Caches the HWND for reuse."""
    if _CASE_COMBO_CACHE[0]:
        # Validate cached HWND.
        if win32gui.IsWindow(_CASE_COMBO_CACHE[0]):
            return _CASE_COMBO_CACHE[0]
        _CASE_COMBO_CACHE[0] = None

    main = _find_robot_main()
    if not main:
        return None

    user32 = _user32_send_setup()
    seen = set()
    found = []

    def walk(parent):
        children = []
        try:
            win32gui.EnumChildWindows(parent,
                                      lambda h, _: children.append(h) or True,
                                      None)
        except Exception:
            return
        for h in children:
            if h in seen:
                continue
            seen.add(h)
            try:
                if win32gui.GetClassName(h) == "ComboBox":
                    count = user32.SendMessageW(h, CB_GETCOUNT, 0, 0)
                    if count > 1:
                        length = user32.SendMessageW(h, CB_GETLBTEXTLEN, 0, 0)
                        if 0 < length < 200:
                            buf = ctypes.create_unicode_buffer(length + 2)
                            user32.SendMessageW(h, CB_GETLBTEXT, 0,
                                                ctypes.addressof(buf))
                            if re.match(r"^\d+\s*:\s*", buf.value):
                                found.append(h)
                                return  # done
            except Exception:
                pass
            walk(h)

    walk(main)
    if found:
        _CASE_COMBO_CACHE[0] = found[0]
        return found[0]
    return None


def _combo_index_for_case(combo, case_number):
    """Look up the combobox item index whose label starts with 'case_number :'."""
    user32 = _user32_send_setup()
    count = user32.SendMessageW(combo, CB_GETCOUNT, 0, 0)
    for i in range(count):
        length = user32.SendMessageW(combo, CB_GETLBTEXTLEN, i, 0)
        if length <= 0 or length > 500:
            continue
        buf = ctypes.create_unicode_buffer(length + 2)
        user32.SendMessageW(combo, CB_GETLBTEXT, i, ctypes.addressof(buf))
        m = re.match(r"^(\d+)\s*:\s*", buf.value)
        if m and int(m.group(1)) == case_number:
            return i
    return -1


def set_current_case(view, case_number, robot):
    """Switch the view to display the given case by driving the toolbar
    ComboBox. CB_SETCURSEL alone updates the dropdown visually but doesn't
    tell Robot to act on the change — we have to fire the full
    selection-change notification chain (SELCHANGE + SELENDOK + CLOSEUP),
    and send it to every ancestor up to the main frame, since MFC routes
    WM_COMMAND through the OnCmdMsg chain and we don't know which level
    Robot's handler lives at."""
    combo = _find_case_combobox()
    if not combo:
        print(f"  [warn] case-selector combobox not found")
        return False

    idx = _combo_index_for_case(combo, case_number)
    if idx < 0:
        print(f"  [warn] case #{case_number} not found in combobox items")
        return False

    user32 = _user32_send_setup()
    user32.SendMessageW(combo, CB_SETCURSEL, idx, 0)

    ctrl_id = user32.GetDlgCtrlID(combo)

    # Walk up ancestor chain.
    ancestors = []
    h = win32gui.GetParent(combo)
    while h:
        ancestors.append(h)
        h = win32gui.GetParent(h)

    for notif in (CBN_SELCHANGE, CBN_SELENDOK, CBN_CLOSEUP):
        wparam = (notif << 16) | (ctrl_id & 0xFFFF)
        for anc in ancestors:
            user32.SendMessageW(anc, WM_COMMAND, wparam, combo)
    return True


def iterate_cases_and_capture(robot):
    """Walk every simple load case, apply the matching preset, and capture."""
    cases_server = robot.Project.Structure.Cases
    coll = cases_server.GetAll()
    view = robot.Project.ViewMngr.GetView(1)

    total = coll.Count
    print(f"\n[info] Iterating {total} cases...")

    captured = 0
    skipped = 0
    failed = 0
    for i in range(1, total + 1):
        c = coll.Get(i)
        if c.Type != TYPE_SIMPLE:
            print(f"  skip: #{c.Number} {c.Name!r} (not simple, Type={c.Type})")
            skipped += 1
            continue

        is_wind = (c.Nature == NATURE_WIND)
        preset = PRESET_WIND if is_wind else PRESET_NON_WIND
        kind = "WIND" if is_wind else "GENERAL"

        print(f"\n  case #{c.Number} {c.Name!r}  [{kind}]")
        if not set_current_case(view, c.Number, robot):
            failed += 1
            continue
        # Give Robot time to actually re-render the new case before we
        # screen-capture it. Without this delay the capture grabs the
        # previous case's bitmap.
        time.sleep(0.8)
        apply_preset(view, preset)
        time.sleep(0.5)

        label = f"{c.Number} - {c.Name}"
        if fill_capture_dialog(label):
            print(f"    [ok] saved as {label!r}")
            captured += 1
        else:
            print(f"    [warn] capture failed")
            failed += 1

    print(f"\n[summary] captured={captured} skipped={skipped} failed={failed}")


def _find_robot_main():
    """Return HWND of Robot's main frame (class RoboBATRobot97)."""
    found = []

    def cb(h, _):
        if not win32gui.IsWindowVisible(h):
            return
        if win32gui.GetClassName(h) == "RoboBATRobot97":
            found.append(h)
        elif "Robot Structural Analysis" in win32gui.GetWindowText(h):
            found.append(h)

    win32gui.EnumWindows(cb, None)
    return found[0] if found else None


def _get_active_mdi_child(main_hwnd):
    """Find the active MDI child (the View window) inside Robot's main frame.
    Robot's keyboard accelerators only fire when this child has focus."""
    WM_MDIGETACTIVE = 0x0229

    # Find MDIClient (standard Win32 MDI container).
    mdi = []

    def cb(h, _):
        if win32gui.GetClassName(h) == "MDIClient":
            mdi.append(h)

    win32gui.EnumChildWindows(main_hwnd, cb, None)
    if mdi:
        active = ctypes.windll.user32.SendMessageW(mdi[0], WM_MDIGETACTIVE, 0, 0)
        if active:
            return active

    # Fallback: pick the largest visible child window (likely the active view).
    candidates = []

    def cb2(h, _):
        if not win32gui.IsWindowVisible(h):
            return
        l, t, r, b = win32gui.GetWindowRect(h)
        candidates.append((h, (r - l) * (b - t)))

    win32gui.EnumChildWindows(main_hwnd, cb2, None)
    if candidates:
        candidates.sort(key=lambda x: -x[1])
        return candidates[0][0]
    return None


def focus_robot_window():
    """Bring Robot to foreground AND give focus to its active MDI View child.
    Returns (main_hwnd, view_hwnd)."""
    main = _find_robot_main()
    if not main:
        sys.exit("[ERROR] Robot main window not found.")

    if win32gui.IsIconic(main):
        win32gui.ShowWindow(main, win32con.SW_RESTORE)

    # No-op keystroke to satisfy Windows' SetForegroundWindow input check.
    try:
        ctypes.windll.user32.keybd_event(0, 0, 0, 0)
        ctypes.windll.user32.keybd_event(0, 0, 2, 0)
    except Exception:
        pass

    try:
        win32gui.SetForegroundWindow(main)
    except Exception:
        import win32process, win32api
        fg = win32gui.GetForegroundWindow()
        fg_thread, _ = win32process.GetWindowThreadProcessId(fg)
        cur_thread = win32api.GetCurrentThreadId()
        ctypes.windll.user32.AttachThreadInput(cur_thread, fg_thread, True)
        try:
            win32gui.BringWindowToTop(main)
            win32gui.SetForegroundWindow(main)
        finally:
            ctypes.windll.user32.AttachThreadInput(cur_thread, fg_thread, False)

    time.sleep(0.3)

    # Now route focus into the actual View MDI child — Ctrl+Alt+Q won't fire
    # while a docked panel or the menu bar has focus.
    view = _get_active_mdi_child(main)
    if view:
        # AttachThreadInput trick is needed because SetFocus across threads
        # only works if the calling thread is attached to the target's queue.
        import win32process, win32api
        target_thread, _ = win32process.GetWindowThreadProcessId(view)
        cur_thread = win32api.GetCurrentThreadId()
        ctypes.windll.user32.AttachThreadInput(cur_thread, target_thread, True)
        try:
            ctypes.windll.user32.SetFocus(view)
        finally:
            ctypes.windll.user32.AttachThreadInput(cur_thread, target_thread,
                                                   False)
    time.sleep(0.2)
    return main, view


# ---- SendInput-based Ctrl+Alt+Q (no extra dependency) -----------------------

_user32 = ctypes.WinDLL("user32", use_last_error=True)
_PUL = ctypes.POINTER(ctypes.c_ulong)


class _KEYBDINPUT(ctypes.Structure):
    _fields_ = [("wVk", wintypes.WORD),
                ("wScan", wintypes.WORD),
                ("dwFlags", wintypes.DWORD),
                ("time", wintypes.DWORD),
                ("dwExtraInfo", _PUL)]


class _INPUT_U(ctypes.Union):
    _fields_ = [("ki", _KEYBDINPUT)]


class _INPUT(ctypes.Structure):
    _fields_ = [("type", wintypes.DWORD),
                ("u", _INPUT_U)]


_INPUT_KEYBOARD = 1
_KEYEVENTF_KEYUP = 0x0002
_KEYEVENTF_UNICODE = 0x0004
_VK_CONTROL = 0x11
_VK_MENU = 0x12        # Alt
_VK_Q = ord("Q")
_VK_A = ord("A")
_VK_RETURN = 0x0D


def _key(vk, up=False):
    flags = _KEYEVENTF_KEYUP if up else 0
    evt = _INPUT(type=_INPUT_KEYBOARD,
                 u=_INPUT_U(ki=_KEYBDINPUT(wVk=vk, wScan=0, dwFlags=flags,
                                           time=0, dwExtraInfo=None)))
    _user32.SendInput(1, ctypes.byref(evt), ctypes.sizeof(evt))


def _unicode_char(ch, up=False):
    flags = _KEYEVENTF_UNICODE | (_KEYEVENTF_KEYUP if up else 0)
    evt = _INPUT(type=_INPUT_KEYBOARD,
                 u=_INPUT_U(ki=_KEYBDINPUT(wVk=0, wScan=ord(ch), dwFlags=flags,
                                           time=0, dwExtraInfo=None)))
    _user32.SendInput(1, ctypes.byref(evt), ctypes.sizeof(evt))


def type_text(s):
    for ch in s:
        _unicode_char(ch)
        _unicode_char(ch, up=True)


def send_ctrl_alt_q():
    """Send Ctrl+Alt+Q with generous delays. First release any stuck modifier
    keys, then press the chord. Uses keybd_event (more reliable than SendInput
    for MDI accelerators)."""
    user32 = ctypes.windll.user32
    KEYUP = 0x0002

    def down(vk):
        user32.keybd_event(vk, 0, 0, 0)

    def up(vk):
        user32.keybd_event(vk, 0, KEYUP, 0)

    # Release any modifier that might be stuck from earlier keystrokes.
    for vk in (_VK_CONTROL, _VK_MENU,
               0xA0, 0xA1,    # L/R Shift
               0xA2, 0xA3,    # L/R Ctrl
               0xA4, 0xA5):   # L/R Alt
        up(vk)
    time.sleep(0.05)

    down(_VK_CONTROL); time.sleep(0.05)
    down(_VK_MENU);    time.sleep(0.05)
    down(_VK_Q);       time.sleep(0.1)
    up(_VK_Q);         time.sleep(0.05)
    up(_VK_MENU);      time.sleep(0.05)
    up(_VK_CONTROL);   time.sleep(0.05)


def _find_dialog(timeout=5.0):
    """Locate the 'Screen Capture' dialog window after Ctrl+Alt+Q."""
    end = time.time() + timeout
    while time.time() < end:
        hwnd = win32gui.FindWindow(None, "Screen Capture")
        if hwnd:
            return hwnd
        match = []

        def cb(h, _):
            if not win32gui.IsWindowVisible(h):
                return
            if "Capture" in win32gui.GetWindowText(h):
                match.append(h)

        win32gui.EnumWindows(cb, None)
        if match:
            return match[0]
        time.sleep(0.1)
    return None


def _dump_visible_windows():
    print("[debug] visible top-level windows:")

    def cb(h, _):
        if not win32gui.IsWindowVisible(h):
            return
        title = win32gui.GetWindowText(h)
        if not title:
            return
        cls = win32gui.GetClassName(h)
        print(f"    hwnd={h:#x}  class={cls!r}  title={title!r}")

    win32gui.EnumWindows(cb, None)


def _set_label_text(dialog_hwnd, text):
    """Locate the Label edit control inside the dialog and write `text`
    into it via WM_SETTEXT. The Label is the first Edit child in z-order
    (other edits are Comment, Resolution and Scale, which come after).

    We pass the address of a wchar buffer (not c_wchar_p directly) because
    elsewhere we configured SendMessageW.argtypes to LPARAM (int)."""
    edits = []

    def cb(h, _):
        if win32gui.GetClassName(h) == "Edit":
            edits.append(h)

    win32gui.EnumChildWindows(dialog_hwnd, cb, None)
    if not edits:
        return False

    label_edit = edits[0]
    WM_SETTEXT = 0x000C
    buf = ctypes.create_unicode_buffer(text)
    _user32_send_setup()  # ensure argtypes match
    ctypes.windll.user32.SendMessageW(label_edit, WM_SETTEXT, 0,
                                      ctypes.addressof(buf))
    return True


def _click_ok(dialog_hwnd):
    """Click the OK button inside a dialog without using the Enter key
    (the Label field is multi-line, so Enter inserts a newline)."""
    # IDOK control id is 1 in standard Win32 dialogs.
    ok = win32gui.GetDlgItem(dialog_hwnd, 1)
    if not ok:
        # Fallback: enumerate children looking for one labelled OK.
        found = []

        def cb(h, _):
            if win32gui.GetWindowText(h).strip().upper() in ("OK", "&OK"):
                found.append(h)

        win32gui.EnumChildWindows(dialog_hwnd, cb, None)
        if not found:
            return False
        ok = found[0]
    # BM_CLICK = 0x00F5
    win32gui.SendMessage(ok, 0x00F5, 0, 0)
    return True


def open_capture_dialog(max_attempts=3):
    """Send Ctrl+Alt+Q and wait for the Screen Capture dialog to appear.
    Retries if the first keystroke didn't reach Robot."""
    for attempt in range(1, max_attempts + 1):
        main, view = focus_robot_window()
        time.sleep(0.6)
        fg = win32gui.GetForegroundWindow()
        fg_title = win32gui.GetWindowText(fg)
        view_str = f"{view:#x}" if view else "None"
        print(f"[debug] attempt {attempt}: foreground = {fg_title!r}, "
              f"view_child = {view_str}")

        send_ctrl_alt_q()
        time.sleep(0.3)

        dialog = _find_dialog(timeout=3.0)
        if dialog:
            return dialog
        print(f"[debug]   no Screen Capture dialog after attempt {attempt}")
    return None


def fill_capture_dialog(label_text):
    """Open the Screen Capture dialog, overwrite the Label field via
    WM_SETTEXT, and click OK via BM_CLICK (Enter would insert a newline
    because the Label field is multi-line)."""
    dialog = open_capture_dialog()
    if not dialog:
        print("[warn] Screen Capture dialog never appeared.")
        _dump_visible_windows()
        return False
    if not _set_label_text(dialog, label_text):
        print("[warn] Label edit control not found inside dialog.")
        return False
    time.sleep(0.1)
    if not _click_ok(dialog):
        print("[warn] OK button not found inside dialog — capture not saved.")
        return False
    return True


# ---- main -------------------------------------------------------------------

def main():
    if "--list-attrs" in sys.argv:
        connect_to_robot()
        list_attrs()
        return

    if "--probe" in sys.argv:
        robot = connect_to_robot()
        probe(robot)
        return

    if "--scan" in sys.argv:
        robot = connect_to_robot()
        scan(robot)
        return

    if "--state" in sys.argv:
        robot = connect_to_robot()
        state(robot)
        return

    if "--probe-cases" in sys.argv:
        robot = connect_to_robot()
        probe_cases(robot)
        return

    if "--probe-case-switch" in sys.argv:
        robot = connect_to_robot()
        probe_case_switch(robot)
        return

    if "--probe-drawing-case" in sys.argv:
        robot = connect_to_robot()
        probe_drawing_case(robot)
        return

    if "--test-case-switch" in sys.argv:
        robot = connect_to_robot()
        test_case_switch(robot)
        return

    if "--probe-combo" in sys.argv:
        robot = connect_to_robot()
        probe_combo(robot)
        return

    if "--probe-combo-items" in sys.argv:
        robot = connect_to_robot()
        probe_combo_items(robot)
        return

    robot = connect_to_robot()
    view = robot.Project.ViewMngr.GetView(1)

    # 1. STRUCTURE VIEW capture (overall geometry).
    print("[step 1/2] STRUCTURE VIEW")
    apply_preset(view, PRESET_STRUCTURE, verbose=True)
    focus_robot_window()
    if fill_capture_dialog(LABEL_NAME):
        print(f"[ok] saved as {LABEL_NAME!r}")
    else:
        print(f"[warn] STRUCTURE VIEW capture failed — continuing with cases")

    # 2. Per-load-case captures.
    print("\n[step 2/2] per-case captures")
    iterate_cases_and_capture(robot)


if __name__ == "__main__":
    main()
