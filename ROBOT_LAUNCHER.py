"""Robot Automation Suite — combined launcher for all 7 VBA Robot tools.

Each tool runs exactly as it did via its original .bat file: as a separate
`python -u <script>.py` process in this folder. Running the scripts out of
process (instead of importing + calling them directly) is what makes the
Stop button actually work — a Python thread cannot be force-killed safely,
but a child process can be terminated instantly, even mid blocking COM/
Win32 call, via TerminateProcess.

stdout/stderr of the running tool are streamed live into the on-screen
console; input() prompts from the tool show up in the console and can be
answered from the input box at the bottom (Enter submits, like a terminal).
"""

import os
import sys
import re
import json
import queue
import tempfile
import threading
import subprocess

if getattr(sys, "frozen", False):
    # PyInstaller onefile: __file__ resolves inside the temp extraction
    # folder (sys._MEIPASS), not next to the .exe. Use the .exe's own
    # folder instead so the tool scripts are actually found.
    BASE_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog

YES_NO_RE = re.compile(r"\(\s*y\s*/\s*n\s*\)", re.IGNORECASE)
YES_NO_DEFAULT_RE = re.compile(r"\[\s*([yn])\s*\]", re.IGNORECASE)

# Section list, printed by auto_steel_verify.py select_sections():
#   "  [ 1]  W150x150                    ( 24 bars)"
SECTION_ITEM_RE = re.compile(r"^\[\s*(\d+)\]\s+(.+?)\s+\(\s*(\d+)\s*bars\)$")

# Combination list, printed by delete_combinations.py main():
#   "  18  ULS    1.05DL+1.27LL+1.6(WIND X)"
# Type column matched as \S+ (not a fixed ULS/SLS/... whitelist): if a
# combo's CastTo to IRobotCaseCombination fails, list_combinations() falls
# back to a bare "?" with no digit, which a "\?\d+" alternative would miss
# and silently break panel detection for the whole list.
COMBO_ITEM_RE = re.compile(r"^(\d+)\s+(\S+)\s+(.+)$")

# Load-case list, printed by delete_load_cases.py main():
#   "#4 [Seismic] EQx (มยผ.1301-61)"
LOAD_CASE_ITEM_RE = re.compile(r"^#(\d+)\s+\[(\w+)\]\s+(.+)$")

# Case-by-nature rows, printed by auto_load_combination_kfg2566.py main():
#   "#DL 1 DL1" / "#WL 8 WIND X" / "#EQ 4 EQx (มยผ.1301-61)"
KFG_CASE_ROW_RE = re.compile(r"^#(DL|LL|WL|EQ) (\d+) (.+)$")
KFG_CONFIG_PROMPT = "กำหนดค่า Load Combination:"
# auto_load_combination_asce7.py (must equal its CONFIG_PROMPT; tests/test_launcher_asce.py)
ASCE_CASE_ROW_RE = re.compile(r"^#(DL|LL|SN|WL|EQ) (\d+) (.+)$")
ASCE_CONFIG_PROMPT = "กำหนดค่า Load Combination (ASCE 7-16):"
ASCE_SDS_RE = re.compile(r"^#SDS (\d*\.?\d+)$")   # S_DS remembered from AUTO SEISMIC
# AUTOREPORT panel; must equal report_ratio.REPORT_PROMPT (tests/test_launcher_report.py)
REPORT_PROMPT = "ข้อมูลเล่มรายงาน:"
# must equal report_ratio.PC_OPEN_PROMPT (tests/test_launcher_report.py)
PC_OPEN_PROMPT = "กรุณากดเปิด Printout Composition หากกดเปิดแล้ว กด ตกลง"

# Story-weight row list, printed by auto_seismic_mayp.py get_story_weights():
#   "#1 Z=3.000 h=3.000 nodes=4"
STORY_ROW_RE = re.compile(r"^#(\d+)\s+Z=(-?[\d.]+)\s+h=(-?[\d.]+)\s+nodes=(\d+)$")

# Exact (stripped) prompt text -> which popup to show. These are the complete
# set of input() prompts across the 8 tool scripts as of writing; anything
# not listed here still falls back to the manual "พิมพ์ตอบ" box below.
FACTOR_PROMPTS = {"Factor Dead Load:", "Factor Live Load:", "Factor Wind Load:", "Factor Seismic Load:"}
# "  Seismic Load : 2 Cases [...]" lines printed by autoloadcombination_Definefactor.py
DETECTED_CASES_RE = re.compile(r"^\s*(Dead|Live|Wind|Seismic) Load : (\d+) Cases")
COMBO_TYPE_PROMPT = "Combination Type (0=ULS, 1=SLS):"
SECTION_SELECT_PROMPT = "เลือก section:"
DELETE_SELECT_PROMPT = "ลบเคสไหน:"
LOAD_CASE_DELETE_PROMPT = "ลบ Load Case ไหน:"
PRESS_ENTER_PROMPT = "กด Enter เพื่อปิด..."
STORY_WEIGHTS_PROMPT = "กรอกน้ำหนักทุกชั้น (คั่นด้วยจุลภาค, kN):"
SITE_SELECT_PROMPT = "เลือกที่ตั้งไซต์ (พิมพ์ NW|จังหวัด|อำเภอ หรือ BKK|โซน):"
LEVEL_EXCLUDE_PROMPT = "เลือกระดับที่จะตัดออก (ไม่ใช่ชั้นอาคาร เช่น ฐานราก, จุดพิเศษ):"
CHOICE_PROMPT_SUFFIX = " — เลือกจากลิสต์:"
# Generic "[N] label" list items, printed by auto_seismic_mayp.py choose_from_list()
CHOICE_ITEM_RE = re.compile(r"^\[\s*(\d+)\]\s+(.+)$")
# Generic "<label> [ค่าเริ่มต้น=X]:" prompt, printed by auto_seismic_mayp.py
# ask_float() whenever it's called with a default value. Anchored on ":$"
# (not a literal suffix comparison) so it survives .strip() removing
# whatever trailing whitespace was in the original printed prompt --
# see ask_float()'s docstring for why that matters (same bug class as the
# CHOICE_PROMPT_SUFFIX trailing-space issue).
FLOAT_PROMPT_RE = re.compile(r"^(.*) \[ค่าเริ่มต้น=(-?[\d.eE+]+)\]:$")

# Exact text of the 4 fixed choose_from_list() prompts in auto_seismic_mayp.py
# main() -- these have no dynamic content so (unlike the T-period prompt) they
# can be exact-text staged. Must mirror choose_from_list()'s
# "<label>.rstrip(':').rstrip() + CHOICE_PROMPT_SUFFIX" transform exactly;
# keep in sync with the call-site label strings there.
SITE_CLASS_CHOICE_PROMPT = "เลือกประเภทชั้นดิน" + CHOICE_PROMPT_SUFFIX
OCCUPANCY_CHOICE_PROMPT = "เลือกประเภทความสำคัญอาคาร (Occupancy Category)" + CHOICE_PROMPT_SUFFIX
STRUCTURAL_SYSTEM_CHOICE_PROMPT = "เลือกระบบโครงสร้างต้านแรงด้านข้าง (ตารางที่ 2.3-1)" + CHOICE_PROMPT_SUFFIX
MATERIAL_CHOICE_PROMPT = ("วัสดุโครงสร้างหลัก (สำหรับสูตรประมาณคาบการสั่น T, สมการ 3.3-1/3.3-2)"
                          + CHOICE_PROMPT_SUFFIX)


# --- popups that fit any screen ----------------------------------------------------
# The launcher is DPI-unaware, so on another PC Windows scales the whole UI evenly
# with that PC's display scaling; what changes is how much screen is left. Every popup
# therefore goes through fit_popup(): kept inside the usable screen area (no taskbar),
# and a popup built on popup_body() scrolls when it is taller than the screen, with
# its button bar always visible.

WINDOW_CHROME = 48          # title bar + borders that winfo_reqheight() does not include
SCREEN_MARGIN = 8


def work_area(widget) -> tuple[int, int, int, int]:
    """(left, top, right, bottom) of the usable area of the monitor the widget is on."""
    try:
        import ctypes
        from ctypes import wintypes

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", wintypes.RECT),
                        ("rcWork", wintypes.RECT), ("dwFlags", wintypes.DWORD)]
        user32 = ctypes.windll.user32
        user32.MonitorFromPoint.argtypes = [wintypes.POINT, wintypes.DWORD]
        user32.MonitorFromPoint.restype = wintypes.HANDLE
        user32.GetMonitorInfoW.argtypes = [wintypes.HANDLE, ctypes.POINTER(MONITORINFO)]
        top = widget.winfo_toplevel()
        pt = wintypes.POINT(top.winfo_rootx() + top.winfo_width() // 2,
                            top.winfo_rooty() + top.winfo_height() // 2)
        mi = MONITORINFO()
        mi.cbSize = ctypes.sizeof(mi)
        if user32.GetMonitorInfoW(user32.MonitorFromPoint(pt, 2), ctypes.byref(mi)):  # 2 = nearest
            r = mi.rcWork
            return r.left, r.top, r.right, r.bottom
    except Exception:
        pass
    return 0, 0, widget.winfo_screenwidth(), widget.winfo_screenheight()


def popup_body(win) -> ttk.Frame:
    """Scrolling content area for a popup. Put the content in the returned frame and
    the button bar straight in win; fit_popup() then sizes it to the screen."""
    outer = ttk.Frame(win)
    bg = ttk.Style().lookup("TFrame", "background") or None
    canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0, background=bg,
                       yscrollincrement=20)
    vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=vsb.set)
    canvas.pack(side="left", fill="both", expand=True)
    inner = ttk.Frame(canvas)
    item = canvas.create_window((0, 0), window=inner, anchor="nw")
    win._scroll = (outer, canvas, vsb, inner)
    win._scroll_max = None                       # (max width, max height) once fitted

    def refit(_e=None):
        canvas.configure(scrollregion=(0, 0, inner.winfo_reqwidth(), inner.winfo_reqheight()))
        if win._scroll_max is None:
            return
        max_w, max_h = win._scroll_max
        need_w, need_h = inner.winfo_reqwidth(), inner.winfo_reqheight()
        if need_h > max_h:
            if not vsb.winfo_ismapped():
                vsb.pack(side="right", fill="y", before=canvas)
        elif vsb.winfo_ismapped():
            vsb.pack_forget()
        canvas.configure(width=min(need_w, max_w), height=min(need_h, max_h))
    win._scroll_refit = refit
    inner.bind("<Configure>", refit)
    # a window made wider/taller by the user stretches the content frame with it
    canvas.bind("<Configure>", lambda e: canvas.itemconfigure(
        item, width=max(e.width, inner.winfo_reqwidth())))
    return inner


def _wheel(event):
    """Mouse wheel over a popup_body scrolls it, except over a list or text box that
    can scroll by itself."""
    try:
        w = event.widget.winfo_containing(event.x_root, event.y_root)
    except (KeyError, tk.TclError, AttributeError):
        return
    if w is None:
        return
    if isinstance(w, (tk.Listbox, tk.Text)) and tuple(w.yview()) != (0.0, 1.0):
        return
    sc = getattr(w.winfo_toplevel(), "_scroll", None)
    if sc and sc[2].winfo_ismapped():
        sc[1].yview_scroll(-3 if event.delta > 0 else 3, "units")


def fit_popup(win, area=None) -> None:
    """Size and place a finished popup for this screen (call it after the button bar
    is packed, before grab_set)."""
    win.update_idletasks()
    left, top, right, bottom = area or work_area(win.master)
    avail_w = right - left - 2 * SCREEN_MARGIN
    avail_h = bottom - top - WINDOW_CHROME - SCREEN_MARGIN
    sc = getattr(win, "_scroll", None)
    if sc:
        outer = sc[0]
        bars = [w for w in win.pack_slaves() if w is not outer]
        infos = [w.pack_info() for w in bars]
        for w in bars:
            w.pack_forget()
        for w, info in reversed(list(zip(bars, infos))):     # bars hug the bottom, in order
            info.pop("in", None)
            info["side"] = "bottom"
            w.pack(**info)
        outer.pack(side="top", fill="both", expand=True)
        win.update_idletasks()
        bars_h = sum(w.winfo_reqheight() for w in bars)
        win._scroll_max = (avail_w - 20, max(avail_h - bars_h, 120))
        win._scroll_refit()
        win.resizable(True, True)
        win.minsize(min(320, avail_w), min(240, avail_h))
        if not getattr(win._root(), "_wheel_bound", False):
            win._root().bind_all("<MouseWheel>", _wheel, add="+")
            win._root()._wheel_bound = True
        win.update_idletasks()
    w, h = win.winfo_reqwidth(), win.winfo_reqheight()
    m = re.match(r"(\d+)x(\d+)", win.wm_geometry())            # a size the popup set itself
    if m and int(m.group(1)) > 1:
        w, h = max(w, int(m.group(1))), max(h, int(m.group(2)))
    if h > avail_h:                                            # fixed-size popup on a short screen
        h = avail_h
        win.geometry(f"{w}x{h}")
    parent = win.master.winfo_toplevel()
    cx = parent.winfo_rootx() + parent.winfo_width() // 2
    cy = parent.winfo_rooty() + parent.winfo_height() // 2
    x = min(max(left + SCREEN_MARGIN, cx - w // 2), right - SCREEN_MARGIN - w)
    y = min(max(top + SCREEN_MARGIN, cy - h // 2), bottom - WINDOW_CHROME - h)
    win.geometry(f"+{max(left, x)}+{max(top, y)}")


class SelectPanel:
    """Modal multi-select list panel used for 'choose items from a list' prompts."""

    def __init__(self, parent, title, prompt_text, items, get_value, get_label):
        self.result = None
        self.values = [get_value(it) for it in items]

        win = tk.Toplevel(parent)
        win.title(title)
        win.transient(parent)
        win.geometry("480x420")
        win.protocol("WM_DELETE_WINDOW", self._make_cancel(win))

        ttk.Label(win, text=prompt_text, padding=(12, 12, 12, 4),
                  wraplength=450).pack(anchor="w")

        list_frame = ttk.Frame(win, padding=(12, 0))
        list_frame.pack(fill="both", expand=True)
        self.listbox = tk.Listbox(list_frame, selectmode="extended", font=("Consolas", 10))
        self.listbox.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(list_frame, command=self.listbox.yview)
        sb.pack(side="right", fill="y")
        self.listbox["yscrollcommand"] = sb.set
        for it in items:
            self.listbox.insert("end", get_label(it))

        btns = ttk.Frame(win, padding=12)
        btns.pack(fill="x")
        ttk.Button(btns, text="เลือกทั้งหมด",
                   command=lambda: self.listbox.selection_set(0, "end")).pack(side="left")
        ttk.Button(btns, text="ล้างการเลือก",
                   command=lambda: self.listbox.selection_clear(0, "end")).pack(side="left", padx=6)
        ttk.Button(btns, text="ยกเลิก", command=self._make_cancel(win)).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=self._make_ok(win)).pack(side="right", padx=6)

        fit_popup(win)
        win.grab_set()
        win.wait_window()

    def _make_ok(self, win):
        def ok():
            sel = self.listbox.curselection()
            self.result = ",".join(str(self.values[i]) for i in sel) if sel else ""
            win.destroy()
        return ok

    def _make_cancel(self, win):
        def cancel():
            self.result = "q"
            win.destroy()
        return cancel

# (หัวข้อกลุ่ม, [(ชื่อปุ่ม, สคริปต์, คำอธิบายสั้นๆ ที่แสดงตอนเอาเมาส์ชี้), ...])
# คำอธิบายควรสั้นพอให้อยู่ในแถบสถานะบรรทัดเดียว (~60 ตัวอักษร)
TOOL_GROUPS = [
    ("สร้าง Load / Combination", [
        ("AUTOLOAD (กฎกระทรวง)", "autoloadcombination.py",
         "สร้าง Combination มาตรฐานจาก DL / LL / Wind (ต้องมีครบทั้ง 3)"),
        ("AUTO LOAD_FACTOR", "autoloadcombination_Definefactor.py",
         "สร้าง Combination โดยกำหนดค่า Load Factor เอง (ULS / SLS)"),
        ("AUTO LOAD COMBO (กฎกระทรวง 2566)", "auto_load_combination_kfg2566.py",
         "สร้าง Combination ตามกฎกระทรวง 2566 (วิธีกำลัง / ASD)"),
        ("AUTO LOAD COMBO (ASCE 7-16)", "auto_load_combination_asce7.py",
         "สร้าง Combination ตาม ASCE 7-16 (LRFD / ASD) — คู่กับ AISC 360-16"),
        ("AUTO SEISMIC (มยผ.1301-61)", "auto_seismic_mayp.py",
         "คำนวณและสร้างแรงแผ่นดินไหวสถิตเทียบเท่า ตาม มยผ.1301/1302-61"),
    ]),
    ("จัดการ Case", [
        ("DELETE COMBINATION", "delete_combinations.py",
         "เลือกและลบ Load Combination ที่ไม่ต้องการ"),
        ("DELETE LOAD CASE", "delete_load_cases.py",
         "เลือกและลบ Load Case (ระวัง: กระทบ Combination ที่อ้างถึงเคสนั้น)"),
        ("RE-ORDER LOAD", "reorder_cases.py",
         "เรียงเลขเคสใหม่: Self Weight → DL → LL → WL → Combination"),
    ]),
    ("ตรวจสอบและรายงาน", [
        ("ANALYSIS & STEEL VERIFY", "auto_steel_verify.py",
         "รัน Analysis แล้วตรวจสอบ Steel Design ตาม section ที่เลือก"),
        ("SCREEN CAPTURE", "SCREENCAPTUREv2.py",
         "Capture ภาพโครงสร้างและทุก Load Case เข้า Printout Composition"),
        ("AUTOREPORT", "robot_capture_structure_v2.py",
         "Capture ภาพทั้งหมดแล้ว Print to Word เป็นรายงาน"),
    ]),
]

TOOLS = [(label, script) for _title, _tools in TOOL_GROUPS
         for label, script, _hint in _tools]

CREATE_NEW_PROCESS_GROUP = 0x00000200
CREATE_NO_WINDOW = 0x08000000

# ---- look & feel ---------------------------------------------------------
FONT = "Segoe UI"
C_BG = "#f3f5f8"
C_BORDER = "#d5dbe3"
C_TEXT = "#1f2937"
C_MUTED = "#6b7280"
C_ACCENT = "#2563eb"
C_ACCENT_DARK = "#1d4ed8"
C_ACCENT_SOFT = "#e6efff"
C_OK = "#15803d"
C_WARN = "#c2410c"
C_ERR = "#dc2626"
C_CONSOLE_BG = "#0f172a"
C_CONSOLE_FG = "#e2e8f0"

_STATUS_COLORS = {"idle": C_OK, "run": C_ACCENT, "ok": C_OK,
                  "stop": C_MUTED, "err": C_ERR, "hint": C_MUTED}


def _flat_button(style, name, bg, fg, hover, press, border=None, disabled_bg=None, **extra):
    """ปุ่ม ttk แบบ flat: ตั้ง lightcolor/darkcolor ให้เท่ากับสีพื้น ไม่งั้น clam จะวาดขอบนูนสีขาว/เทาเห็นเป็นกรอบซ้อน"""
    border = border or bg
    disabled_bg = disabled_bg or C_BG
    style.configure(name, background=bg, foreground=fg, bordercolor=border,
                    lightcolor=bg, darkcolor=bg, **extra)
    style.map(name,
              background=[("disabled", disabled_bg), ("pressed", press), ("active", hover)],
              bordercolor=[("disabled", C_BORDER), ("pressed", press), ("active", hover if border == bg else C_ACCENT)],
              lightcolor=[("disabled", disabled_bg), ("pressed", press), ("active", hover)],
              darkcolor=[("disabled", disabled_bg), ("pressed", press), ("active", hover)],
              foreground=[("disabled", "#9ca3af")])


def _apply_theme(root):
    style = ttk.Style(root)
    if "clam" in style.theme_names():
        style.theme_use("clam")

    root.configure(background=C_BG)
    # Toplevel/Listbox เป็น tk widget ธรรมดา ไม่ผ่าน ttk style -- ตั้งผ่าน option database
    # เพื่อให้ panel popup ทุกตัวได้หน้าตาเดียวกันโดยไม่ต้องแก้โค้ดของแต่ละ panel
    root.option_add("*Toplevel.Background", C_BG)
    root.option_add("*Listbox.activestyle", "none")
    root.option_add("*Listbox.borderWidth", 0)
    root.option_add("*Listbox.highlightThickness", 1)
    root.option_add("*Listbox.highlightBackground", C_BORDER)
    root.option_add("*Listbox.highlightColor", C_ACCENT)
    root.option_add("*Listbox.selectBackground", C_ACCENT)
    root.option_add("*Listbox.selectForeground", "#ffffff")

    style.configure(".", background=C_BG, foreground=C_TEXT, font=(FONT, 9),
                    bordercolor=C_BORDER, troughcolor=C_BORDER, focuscolor=C_BG)
    style.map(".", background=[("disabled", C_BG), ("active", C_BG)],
              foreground=[("disabled", "#9ca3af")])

    _flat_button(style, "TButton", "#ffffff", C_TEXT, C_ACCENT_SOFT, "#d6e4ff",
                 border=C_BORDER, padding=(12, 5), borderwidth=1)
    _flat_button(style, "Tool.TButton", "#ffffff", C_TEXT, C_ACCENT_SOFT, "#d6e4ff",
                 border=C_BORDER, padding=(12, 7), borderwidth=1, anchor="w")
    _flat_button(style, "Accent.TButton", C_ACCENT, "#ffffff", C_ACCENT_DARK, "#1e40af",
                 disabled_bg=C_BORDER, padding=(12, 5))
    _flat_button(style, "Stop.TButton", C_ERR, "#ffffff", "#b91c1c", "#991b1b",
                 disabled_bg="#e5e7eb", padding=(10, 4))
    _flat_button(style, "Ghost.TButton", C_BG, C_MUTED, "#e2e8f0", "#cbd5e1",
                 padding=(8, 4))
    style.map("Ghost.TButton", foreground=[("disabled", "#9ca3af"), ("active", C_TEXT)])

    style.configure("TEntry", fieldbackground="#ffffff", bordercolor=C_BORDER,
                    lightcolor=C_BORDER, darkcolor=C_BORDER, padding=4)
    style.map("TEntry", bordercolor=[("focus", C_ACCENT)],
              lightcolor=[("focus", C_ACCENT)], darkcolor=[("focus", C_ACCENT)])
    style.configure("TCombobox", fieldbackground="#ffffff", bordercolor=C_BORDER,
                    lightcolor=C_BORDER, darkcolor=C_BORDER, arrowcolor=C_MUTED, padding=3)
    style.map("TCombobox",
              fieldbackground=[("disabled", C_BG), ("readonly", "#ffffff")],
              foreground=[("disabled", "#9ca3af"), ("readonly", C_TEXT)],
              selectbackground=[("readonly", "#ffffff")],
              selectforeground=[("readonly", C_TEXT)],
              bordercolor=[("focus", C_ACCENT)])
    style.configure("TCheckbutton", background=C_BG)
    style.configure("TRadiobutton", background=C_BG)

    style.configure("Vertical.TScrollbar", troughcolor=C_BG, background="#c3cad4",
                    bordercolor=C_BG, arrowcolor=C_MUTED, lightcolor="#c3cad4",
                    darkcolor="#c3cad4", arrowsize=12)
    style.map("Vertical.TScrollbar", background=[("active", "#a8b1bf")],
              lightcolor=[("active", "#a8b1bf")], darkcolor=[("active", "#a8b1bf")])
    style.configure("Console.Vertical.TScrollbar", troughcolor=C_CONSOLE_BG,
                    background="#334155", bordercolor=C_CONSOLE_BG, arrowcolor="#94a3b8",
                    lightcolor="#334155", darkcolor="#334155", arrowsize=12)
    style.map("Console.Vertical.TScrollbar", background=[("active", "#475569")],
              lightcolor=[("active", "#475569")], darkcolor=[("active", "#475569")])


class ThinProgress(tk.Canvas):
    """เส้นโปรเกรสบาง 3px แบบ indeterminate (ttk.Progressbar ของธีม clam ปรับความหนาไม่ได้)"""

    def __init__(self, parent):
        super().__init__(parent, height=3, background=C_BORDER,
                         highlightthickness=0, borderwidth=0)
        self._bar = self.create_rectangle(0, 0, 0, 3, fill=C_ACCENT, width=0)
        self._job = None
        self._pos = 0.0

    def start(self):
        if self._job is None:
            self._tick()

    def stop(self):
        if self._job is not None:
            self.after_cancel(self._job)
            self._job = None
        self.coords(self._bar, 0, 0, 0, 3)

    def _tick(self):
        w = max(self.winfo_width(), 1)
        seg = w * 0.28
        self._pos = (self._pos + w * 0.02) % (w + seg)
        self.coords(self._bar, self._pos - seg, 0, self._pos, 3)
        self._job = self.after(25, self._tick)


_ERR_LINE_RE = re.compile(r"^(Traceback \(most recent|\w*(Error|Exception)\b)")


def _line_tag(text):
    """เลือกสีของบรรทัดใน Console (ไฮไลต์ผลลัพธ์/ข้อผิดพลาดให้อ่านง่าย)"""
    s = text.strip()
    if not s:
        return None
    if s[0] == "✔":
        return "ok"
    if s[0] == "✘" or s.startswith("ERROR") or _ERR_LINE_RE.match(s):
        return "err"
    if s[0] == "■" or s.startswith(("WARNING", "[warn]")):
        return "warn"
    if s[0] == "▶":
        return "head"
    if len(s) >= 8 and not set(s) - set("=-"):
        return "dim"
    return None


def _is_progress_line(text):
    """บรรทัดที่เหมาะจะโชว์เป็นสถานะล่าสุด (ไม่ใช่เส้นคั่น/ตัวอักษรเดี่ยวๆ จากการตอบ prompt)"""
    s = text.strip()
    return len(s) >= 3 and s[0] != "▶" and bool(set(s) - set("=-"))


def _ensure_dispatch_robot():
    """ปุ่ม "ดึงจาก Robot" รันในโปรเซสของ launcher เอง (ไม่ผ่าน subprocess) -- ใช้ตัวกู้ตัวเดียวกับเครื่องมือ"""
    import gencache_repair
    return gencache_repair.ensure_dispatch("Robot.Application")


def _fmt_num(val):
    if val == int(val):
        return str(int(val))
    return str(val)


def needs_first_run_setup(path: str) -> bool:
    """True until the user has saved the first-launch settings (ตั้งค่าเริ่มต้น)."""
    import report_word as rw
    return not rw.load_settings(path)["setup_done"]


class App:
    def __init__(self, root, first_run_check=True):
        self.root = root
        import report_word as rw
        self._settings_path = os.path.join(BASE_DIR, rw.SETTINGS_FILE)
        self.proc = None
        self.proc_label = None
        self.out_queue = queue.Queue()
        self._current_line = ""
        self._console_lines = []
        self._idle_ticks = 0
        self._prompt_open = False
        self._staged_answers = {}
        self._staged_float_value = None
        self._last_line = ""
        self._saw_error = False
        self._console_visible = False
        self._status_state = ("idle", "พร้อมใช้งาน — เลือกเครื่องมือที่ต้องการ")

        root.title("Robot Automation Suite")
        self._build_ui()
        self._set_status(*self._status_state)
        root.update_idletasks()
        root.minsize(root.winfo_reqwidth(), 0)

        self._poll_queue()
        if first_run_check and needs_first_run_setup(self._settings_path):
            root.after(400, lambda: self._open_settings(first_run=True))

    # -- layout --------------------------------------------------------

    def _build_ui(self):
        root = self.root

        tk.Frame(root, height=3, background=C_ACCENT).pack(fill="x")

        # หัวข้อ + ปุ่ม Console/Stop มุมขวาบน
        header = ttk.Frame(root, padding=(14, 10, 14, 0))
        header.pack(fill="x")
        header.columnconfigure(0, weight=1)
        titles = ttk.Frame(header)
        titles.grid(row=0, column=0, sticky="w")
        ttk.Label(titles, text="Robot Automation Suite",
                  font=(FONT, 13, "bold")).pack(anchor="w")
        ttk.Label(titles, text="เครื่องมืออัตโนมัติสำหรับ Autodesk Robot Structural Analysis",
                  foreground=C_MUTED, font=(FONT, 8)).pack(anchor="w")
        actions = ttk.Frame(header)
        actions.grid(row=0, column=1, sticky="e")
        self.stop_btn = ttk.Button(actions, text="■ หยุด", style="Stop.TButton",
                                   width=7, command=self.stop_tool)
        self.stop_btn.pack(side="right", padx=(4, 0))
        self.stop_btn.state(["disabled"])
        self.console_btn = ttk.Button(actions, text="Console ▸", style="Ghost.TButton",
                                      command=self.toggle_console)
        self.console_btn.pack(side="right")
        ttk.Button(actions, text="⚙ ตั้งค่า", style="Ghost.TButton",
                   command=self._open_settings).pack(side="right", padx=(0, 4))

        # ปุ่มเครื่องมือ จัดกลุ่ม 2 คอลัมน์
        body = ttk.Frame(root, padding=(14, 4, 14, 8))
        body.pack(fill="x")
        body.columnconfigure(0, weight=1, uniform="tool")
        body.columnconfigure(1, weight=1, uniform="tool")

        self.tool_buttons = []   # [(button, script)]
        row = 0
        for g, (title, tools) in enumerate(TOOL_GROUPS):
            ttk.Label(body, text=title, foreground=C_ACCENT,
                      font=(FONT, 9, "bold")).grid(
                row=row, column=0, columnspan=2, sticky="w", pady=(12 if g else 6, 3))
            row += 1
            for i, (label, script, hint) in enumerate(tools):
                missing = not os.path.isfile(os.path.join(BASE_DIR, script))
                b = ttk.Button(body, text=label, style="Tool.TButton",
                               command=lambda l=label, s=script: self.run_tool(l, s))
                b.grid(row=row + i // 2, column=i % 2, sticky="ew", pady=2,
                       padx=(0, 3) if i % 2 == 0 else (3, 0))
                shown = f"ไม่พบไฟล์ {script} ในโฟลเดอร์เดียวกับโปรแกรม" if missing else hint
                b.bind("<Enter>", lambda e, h=shown: self._hint(h))
                b.bind("<Leave>", lambda e: self._hint(None))
                if missing:
                    b.state(["disabled"])
                self.tool_buttons.append((b, script))
            row += (len(tools) + 1) // 2

        # เส้นโปรเกรส + บรรทัดสถานะ
        self.progress = ThinProgress(root)
        self.progress.pack(fill="x")
        self.status = ttk.Label(root, text="", width=1, anchor="w", padding=(14, 6))
        self.status.pack(fill="x")

        # Console (ซ่อนไว้จนกว่าจะรันงาน / กดปุ่ม Console)
        self.console_panel = ttk.Frame(root, padding=(14, 0, 14, 12))
        bar = ttk.Frame(self.console_panel)
        bar.pack(fill="x", pady=(0, 4))
        ttk.Label(bar, text="CONSOLE", foreground=C_MUTED,
                  font=(FONT, 8, "bold")).pack(side="left")
        ttk.Button(bar, text="ล้าง", style="Ghost.TButton",
                   command=self.clear_console).pack(side="right")

        text_wrap = tk.Frame(self.console_panel, background=C_CONSOLE_BG)
        text_wrap.pack(fill="both", expand=True)
        self.console = tk.Text(text_wrap, wrap="word", state="disabled", height=10, width=10,
                               background=C_CONSOLE_BG, foreground=C_CONSOLE_FG,
                               insertbackground=C_CONSOLE_FG, selectbackground="#334155",
                               relief="flat", borderwidth=0, highlightthickness=0,
                               padx=10, pady=8, spacing1=1, font=("Consolas", 9))
        scroll = ttk.Scrollbar(text_wrap, style="Console.Vertical.TScrollbar",
                               command=self.console.yview)
        scroll.pack(side="right", fill="y")
        self.console.pack(side="left", fill="both", expand=True)
        self.console["yscrollcommand"] = scroll.set
        for tag, color in (("ok", "#4ade80"), ("err", "#f87171"), ("warn", "#fbbf24"),
                           ("head", "#60a5fa"), ("dim", "#64748b")):
            self.console.tag_configure(tag, foreground=color)

        # ช่องพิมพ์ตอบ (fallback สำหรับ prompt ที่ไม่มี popup) -- โชว์เฉพาะตอนมีงานรันอยู่
        self.input_frame = ttk.Frame(self.console_panel)
        ttk.Label(self.input_frame, text="พิมพ์ตอบ:", foreground=C_MUTED).pack(side="left")
        self.input_var = tk.StringVar()
        self.input_entry = ttk.Entry(self.input_frame, textvariable=self.input_var)
        self.input_entry.pack(side="left", fill="x", expand=True, padx=6)
        self.input_entry.bind("<Return>", lambda e: self.send_input())
        self.send_btn = ttk.Button(self.input_frame, text="ส่ง", style="Accent.TButton",
                                   width=6, command=self.send_input)
        self.send_btn.pack(side="left")

    # -- status line / hints ---------------------------------------------

    def _fit(self, text):
        w = self.status.winfo_width()
        limit = max(30, int((w - 28) / 6.3)) if w > 60 else 62
        return text if len(text) <= limit else text[:limit - 1] + "…"

    def _show_status(self, kind, text):
        mark = "›" if kind == "hint" else "●"
        self.status.configure(text=f"{mark}  {self._fit(text)}",
                              foreground=_STATUS_COLORS[kind])

    def _open_settings(self, first_run=False):
        """ตั้งค่าเริ่มต้น: the user's own defaults for the AUTOREPORT book (page-header
        Author / Address, cover Author and cover title). Shown by itself on first launch
        (ข้ามไปก่อน = ask again next time) and from the ⚙ ตั้งค่า button any time."""
        import report_word as rw
        cur = rw.load_settings(self._settings_path)
        win = tk.Toplevel(self.root)
        win.title("ตั้งค่าเริ่มต้น" + (" — เปิดใช้งานครั้งแรก" if first_run else ""))
        win.transient(self.root)
        frm = ttk.Frame(popup_body(win), padding=16)
        frm.pack(fill="both", expand=True)
        intro = ("ยินดีต้อนรับ — กรอกค่าเริ่มต้นของคุณสำหรับเล่มรายการคำนวณ (AUTOREPORT)\n"
                 "แก้ไขภายหลังได้ที่ปุ่ม ⚙ ตั้งค่า บนหน้าหลัก") if first_run else \
            "ค่าเริ่มต้นที่จะเติมให้ในหน้าต่าง AUTOREPORT (แก้เฉพาะเล่มได้ที่หน้าต่างนั้น)"
        ttk.Label(frm, text=intro, wraplength=470).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        ttk.Label(frm, text="หัวกระดาษ (ทุกหน้า)", font=(FONT, 9, "bold")).grid(row=1, column=0, columnspan=2, sticky="w")
        ttk.Label(frm, text="Author:").grid(row=2, column=0, sticky="w", pady=2)
        author_var = tk.StringVar(value=cur["author"])
        author_entry = ttk.Entry(frm, textvariable=author_var, width=52)
        author_entry.grid(row=2, column=1, sticky="ew", pady=2)
        ttk.Label(frm, text="Address:").grid(row=3, column=0, sticky="nw", pady=2)
        address_txt = tk.Text(frm, height=2, width=52, font=(FONT, 9), wrap="none")
        address_txt.grid(row=3, column=1, sticky="ew", pady=2)
        address_txt.insert("1.0", cur["address"])
        ttk.Label(frm, text="(เว้นว่าง = ใช้ค่าที่ Robot เขียนไว้)", foreground=C_MUTED
                  ).grid(row=4, column=1, sticky="w")

        ttk.Label(frm, text="หน้าปก", font=(FONT, 9, "bold")).grid(row=5, column=0, columnspan=2, sticky="w", pady=(12, 0))
        ttk.Label(frm, text="Author ที่ปก:").grid(row=6, column=0, sticky="w", pady=2)
        cover_author_var = tk.StringVar(value=cur["cover_author"])
        ttk.Entry(frm, textvariable=cover_author_var, width=52).grid(row=6, column=1, sticky="ew", pady=2)
        ttk.Label(frm, text="หัวเรื่องปก:").grid(row=7, column=0, sticky="w", pady=2)
        cover_title_var = tk.StringVar(value=cur["cover_title"])
        ttk.Entry(frm, textvariable=cover_title_var, width=52).grid(row=7, column=1, sticky="ew", pady=2)
        ttk.Label(frm, text="(เช่น ชื่อบริษัท / ROOF STRUCTURE CALCULATION — เว้นว่าง = ไม่ใส่)",
                  foreground=C_MUTED).grid(row=8, column=1, sticky="w")

        def save():
            try:
                rw.save_settings(self._settings_path, author=author_var.get().strip(),
                                 address=address_txt.get("1.0", "end").strip(),
                                 cover_author=cover_author_var.get().strip(),
                                 cover_title=cover_title_var.get().strip(), setup_done=True)
            except OSError as e:
                messagebox.showerror("บันทึกไม่สำเร็จ", str(e), parent=win)
                return
            win.destroy()
            self._set_status("idle", "บันทึกค่าเริ่มต้นแล้ว")

        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ข้ามไปก่อน" if first_run else "ยกเลิก", command=win.destroy).pack(side="right")
        ttk.Button(btns, text="บันทึก", style="Accent.TButton", command=save).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        fit_popup(win)
        author_entry.focus_set()
        win.grab_set()
        win.wait_window()

    def _set_status(self, kind, text):
        self._status_state = (kind, text)
        self._show_status(kind, text)

    def _hint(self, text):
        if self.proc is not None:
            return
        if text:
            self._show_status("hint", text)
        else:
            self._show_status(*self._status_state)

    def _refresh_run_status(self):
        text = f"กำลังรัน: {self.proc_label}"
        if self._last_line:
            text += f"   ›   {self._last_line}"
        self._set_status("run", text)

    # -- console -------------------------------------------------------

    def toggle_console(self):
        self._set_console_visible(not self._console_visible)

    def _set_console_visible(self, visible):
        if visible == self._console_visible:
            return
        self._console_visible = visible
        if visible:
            self.console_panel.pack(fill="both", expand=True)
            self.console_btn.configure(text="Console ▾")
        else:
            self.console_panel.pack_forget()
            self.console_btn.configure(text="Console ▸")
        # คืนขนาดให้พอดีเนื้อหา (ย่อกลับเมื่อซ่อน / ขยายเมื่อเปิด)
        self.root.geometry("")
        self.root.update_idletasks()
        self._keep_main_on_screen()
        if visible:
            self.console.see("end")

    def _keep_main_on_screen(self):
        """On a short screen the opened console is shortened (it scrolls) so the whole
        window, title bar included, stays above the taskbar."""
        left, top, right, bottom = work_area(self.root)
        avail_h = bottom - top - WINDOW_CHROME - SCREEN_MARGIN
        w, h = self.root.winfo_reqwidth(), self.root.winfo_reqheight()
        if h > avail_h:
            h = avail_h
            self.root.geometry(f"{w}x{h}")
        x = min(max(left, self.root.winfo_x()), max(left, right - w))
        y = min(max(top, self.root.winfo_y()), bottom - WINDOW_CHROME - h)
        self.root.geometry(f"+{x}+{max(top, y)}")
        self.root.update_idletasks()

    def _log(self, text):
        c = self.console
        c.configure(state="normal")
        c.insert("end", text)
        n = text.count("\n")
        if n:
            # บรรทัดที่เพิ่งจบใน chunk นี้ = n บรรทัดก่อนบรรทัดปัจจุบัน (ที่ยังไม่จบ)
            cur = int(c.index("end-1c").split(".")[0])
            for ln in range(cur - n, cur):
                tag = _line_tag(c.get(f"{ln}.0", f"{ln}.end"))
                if tag:
                    c.tag_add(tag, f"{ln}.0", f"{ln}.end")
        c.see("end")
        c.configure(state="disabled")

    def _drain_queue(self):
        """เอาเอาต์พุตที่ค้างในคิวลง Console ทั้งหมด คืน True ถ้ามีข้อมูลใหม่"""
        chunks = []
        try:
            while True:
                chunks.append(self.out_queue.get_nowait())
        except queue.Empty:
            pass
        if not chunks:
            return False
        data = "".join(chunks)
        self._log(data)
        self._update_current_line(data)
        return True

    def _poll_queue(self):
        if self._drain_queue():
            self._idle_ticks = 0
            if self.proc is not None:
                self._refresh_run_status()
        elif self.proc is not None and not self._prompt_open:
            self._idle_ticks += 1
            if self._idle_ticks == 2:
                self._maybe_prompt()

        self.root.after(80, self._poll_queue)

    def _update_current_line(self, s):
        for ch in s:
            if ch == "\n":
                if _is_progress_line(self._current_line):
                    self._last_line = self._current_line.strip()
                if _line_tag(self._current_line) == "err":
                    self._saw_error = True
                self._console_lines.append(self._current_line)
                self._current_line = ""
            else:
                self._current_line += ch

    # -- automatic prompt popups -----------------------------------------
    #
    # Known input() prompts from the 7 tool scripts get an unmissable modal
    # popup instead of relying on the user to notice the "พิมพ์ตอบ" box.
    # Detection is keyed off exact prompt text (not just "output went idle")
    # so a slow COM call between two print()s can never be mistaken for a
    # prompt and steal a keystroke meant for a later, real prompt.

    def _maybe_prompt(self):
        line = self._current_line.strip()
        if not line:
            return
        if line in self._staged_answers:
            # Already answered as part of the combined AUTO LOAD_FACTOR panel.
            self.send_input(text=self._staged_answers.pop(line))
        elif YES_NO_RE.search(line):
            self._run_prompt(self._handle_yes_no, line)
        elif line == "Factor Dead Load:":
            self._run_prompt(self._handle_combined_factor_panel, line)
        elif line in FACTOR_PROMPTS:
            self._run_prompt(self._handle_factor_prompt, line)
        elif line == COMBO_TYPE_PROMPT:
            self._run_prompt(self._handle_combo_type_prompt, line)
        elif line == SECTION_SELECT_PROMPT:
            self._run_prompt(self._handle_section_select, line)
        elif line == DELETE_SELECT_PROMPT:
            self._run_prompt(self._handle_delete_select, line)
        elif line == LOAD_CASE_DELETE_PROMPT:
            self._run_prompt(self._handle_load_case_delete, line)
        elif line == KFG_CONFIG_PROMPT:
            self._run_prompt(self._handle_kfg_combo_config, line)
        elif line == ASCE_CONFIG_PROMPT:
            self._run_prompt(self._handle_asce_combo_config, line)
        elif line == REPORT_PROMPT:
            self._run_prompt(self._handle_report_panel, line)
        elif line == PC_OPEN_PROMPT:
            self._run_prompt(self._handle_ok_cancel, line)
        elif line == STORY_WEIGHTS_PROMPT:
            self._run_prompt(self._handle_story_weights, line)
        elif line == SITE_SELECT_PROMPT:
            self._run_prompt(self._handle_site_select, line)
        elif line == LEVEL_EXCLUDE_PROMPT:
            self._run_prompt(self._handle_seismic_mega_panel, line)
        elif line.endswith(CHOICE_PROMPT_SUFFIX):
            self._run_prompt(self._handle_generic_choice, line)
        elif FLOAT_PROMPT_RE.match(line) and self._staged_float_value is not None:
            # Staged by the seismic mega-panel (T-period prompt's text embeds a
            # computed default value, so it can't be exact-text staged like
            # the other prompts -- this wildcard slot answers whichever float
            # prompt shows up next instead of requiring an exact match).
            val = self._staged_float_value
            self._staged_float_value = None
            self.send_input(text=val)
        elif FLOAT_PROMPT_RE.match(line):
            self._run_prompt(self._handle_float_prompt, line)
        elif line == PRESS_ENTER_PROMPT:
            self._run_prompt(lambda _l: self.send_input(text=""), line)

    def _handle_report_panel(self, line):
        """AUTOREPORT: pick the members for Ratio of Efficiency / Member Verification
        (3 modes, editable), cover title, analysis and summary text; a pasted
        screenshot replaces the table only when the API gave no ratios."""
        import report_ratio as rr
        import report_word as rw
        rows = [r for r in (rr.parse_row(l) for l in self._console_lines) if r]

        win = tk.Toplevel(self.root)
        win.title("AUTOREPORT — ข้อมูลเล่มรายการคำนวณ")
        win.transient(self.root)
        # scrolls when taller than this PC's screen (fit_popup), buttons stay visible
        frm = ttk.Frame(popup_body(win), padding=16)
        frm.pack(fill="both", expand=True)

        header_file = getattr(self, "_settings_path", os.path.join(BASE_DIR, rw.SETTINGS_FILE))
        settings = rw.load_settings(header_file)           # the user's ⚙ ตั้งค่า defaults
        title_on = tk.BooleanVar(value=bool(settings["cover_title"]))
        ttk.Checkbutton(frm, text="หัวเรื่องปก:", variable=title_on).grid(row=0, column=0, sticky="w")
        title_var = tk.StringVar(value=settings["cover_title"] or rw.COVER_TITLE)
        title_entry = ttk.Entry(frm, textvariable=title_var, width=58)
        title_entry.grid(row=0, column=1, columnspan=3, sticky="ew", pady=2)
        title_on.trace_add("write", lambda *_: title_entry.configure(
            state="normal" if title_on.get() else "disabled"))
        # cover "Author:" line (separate from the page-header Author below)
        cover_author_on = tk.BooleanVar(value=bool(settings["cover_author"]))
        ttk.Checkbutton(frm, text="Author ที่ปก:", variable=cover_author_on).grid(row=1, column=0, sticky="w")
        cover_author_var = tk.StringVar(value=settings["cover_author"])
        cover_author_entry = ttk.Entry(frm, textvariable=cover_author_var, width=58)
        cover_author_entry.grid(row=1, column=1, columnspan=3, sticky="ew", pady=2)
        cover_author_on.trace_add("write", lambda *_: cover_author_entry.configure(
            state="normal" if cover_author_on.get() else "disabled"))
        title_entry.configure(state="normal" if title_on.get() else "disabled")
        cover_author_entry.configure(state="normal" if cover_author_on.get() else "disabled")
        # page header: Author / Address replace what Robot writes (blank = keep Robot's)
        author_default, address_default = settings["author"], settings["address"]
        ttk.Label(frm, text="หัวกระดาษ", font=(FONT, 9, "bold")).grid(row=12, column=0, sticky="w", pady=(12, 2))
        ttk.Label(frm, text="(เว้นว่าง = ใช้ค่าจาก Robot)", foreground=C_MUTED
                  ).grid(row=12, column=1, columnspan=3, sticky="w", pady=(12, 2))
        ttk.Label(frm, text="Author:").grid(row=13, column=0, sticky="w")
        author_var = tk.StringVar(value=author_default)
        ttk.Entry(frm, textvariable=author_var, width=58).grid(row=13, column=1, columnspan=3, sticky="ew", pady=2)
        ttk.Label(frm, text="Address:").grid(row=14, column=0, sticky="nw", pady=2)
        address_txt = tk.Text(frm, height=2, width=58, font=(FONT, 9), wrap="none")
        address_txt.grid(row=14, column=1, columnspan=3, sticky="ew", pady=2)
        address_txt.insert("1.0", address_default)
        # camera for every capture: the user's own view in Robot, or a standard projection
        import robot_capture_api as rca
        ttk.Label(frm, text="ภาพโครงสร้าง", font=(FONT, 9, "bold")).grid(row=15, column=0, sticky="w", pady=(12, 2))
        ttk.Label(frm, text="มุมกล้อง:").grid(row=16, column=0, sticky="w")
        camera_var = tk.StringVar(value=rca.CAMERA_CHOICES[0][0])
        ttk.Combobox(frm, textvariable=camera_var, state="readonly", width=56,
                     values=[label for label, _ in rca.CAMERA_CHOICES]
                     ).grid(row=16, column=1, columnspan=3, sticky="ew", pady=2)
        info_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(frm, variable=info_var,
                        text="ใส่หน้า INFORMATION (เล่มรายการตรวจสอบโครงสร้าง) — ไม่ติ๊ก = เล่มรายการคำนวณออกแบบ"
                        ).grid(row=10, column=0, columnspan=4, sticky="w", pady=(10, 0))
        # one Status / หมายเหตุ choice per topic of report_information.docx
        topics = [t for t in (rr.parse_info_topic(l) for l in self._console_lines) if t]
        status_default, note_default = rr.default_status(rows)
        blank = "(ว่าง)"
        info_rows = []                                   # [(topic, status_var, note_var)]
        info_widgets = []
        if topics:
            grid = ttk.Frame(frm)
            grid.grid(row=11, column=0, columnspan=4, sticky="w", padx=(22, 0), pady=(4, 0))
            for c, h in enumerate(("Topic", "Status", "หมายเหตุ")):
                ttk.Label(grid, text=h, foreground=C_MUTED).grid(row=0, column=c, sticky="w", padx=(0, 10))
            for i, topic in enumerate(topics, 1):
                ttk.Label(grid, text=topic).grid(row=i, column=0, sticky="w", padx=(0, 10))
                sv = tk.StringVar(value=status_default)
                nv = tk.StringVar(value=note_default or blank)
                cb1 = ttk.Combobox(grid, textvariable=sv, values=rr.STATUS_CHOICES, state="readonly", width=10)
                cb2 = ttk.Combobox(grid, textvariable=nv, state="readonly", width=16,
                                   values=[n or blank for n in rr.NOTE_CHOICES])
                cb1.grid(row=i, column=1, sticky="w", padx=(0, 10), pady=1)
                cb2.grid(row=i, column=2, sticky="w", pady=1)
                info_rows.append((topic, sv, nv))
                info_widgets += [cb1, cb2]

            def sync_info(*_):
                for w in info_widgets:
                    w.configure(state="readonly" if info_var.get() else "disabled")
            info_var.trace_add("write", sync_info)
            sync_info()

        ttk.Label(frm, text="Member ที่แสดง", font=(FONT, 9, "bold")).grid(row=2, column=0, sticky="w", pady=(12, 2))
        mode_var = tk.IntVar(value=1)
        modes = ttk.Frame(frm)
        modes.grid(row=3, column=0, columnspan=4, sticky="w")
        for v, text in ((1, "1  Ratio สูงสุดของแต่ละขนาดหน้าตัด"),
                        (2, "2  Ratio สูงสุดของแต่ละประเภทหน้าตัด"),
                        (3, "3  Ratio สูงสุด 4 ตัวแรก")):
            ttk.Radiobutton(modes, text=text, variable=mode_var, value=v).pack(anchor="w")

        lb = tk.Listbox(frm, height=6, width=64, font=("Consolas", 9), exportselection=False)
        lb.grid(row=4, column=0, columnspan=4, sticky="ew", pady=4)
        ttk.Label(frm, text="เลข member (แก้ได้):").grid(row=5, column=0, sticky="w")
        members_var = tk.StringVar()
        ttk.Entry(frm, textvariable=members_var, width=58).grid(row=5, column=1, columnspan=3, sticky="ew")

        def refresh(*_):
            sel = rr.select_members(rows, mode_var.get())
            lb.delete(0, "end")
            for r in sel:
                lb.insert("end", f"{r.member:>6}  {r.section:<24} Ratio {r.ratio:5.2f}")
            members_var.set(" ".join(str(r.member) for r in sel))
        mode_var.trace_add("write", refresh)
        refresh()

        image = {"path": None, "thumb": None}
        if not rows:
            lb.insert("end", "อ่านค่า Ratio จาก Robot ไม่ได้ — วางภาพตาราง Ratio ที่แคปไว้แทน")
            paste = ttk.Frame(frm)
            paste.grid(row=6, column=0, columnspan=4, sticky="w", pady=(8, 0))
            preview = ttk.Label(paste, text="(ยังไม่มีภาพ)", foreground=C_MUTED)

            def do_paste(*_):
                from PIL import ImageGrab, ImageTk
                img = ImageGrab.grabclipboard()
                if img is None or not hasattr(img, "save"):
                    messagebox.showinfo("ไม่มีภาพ", "ใน Clipboard ยังไม่มีภาพ — แคปตารางก่อน (Win+Shift+S)", parent=win)
                    return
                path = os.path.join(tempfile.mkdtemp(prefix="autoreport_"), "ratio.png")
                img.save(path)
                thumb = img.copy()
                thumb.thumbnail((360, 200))
                image["path"], image["thumb"] = path, ImageTk.PhotoImage(thumb)
                preview.configure(image=image["thumb"], text="")
            ttk.Button(paste, text="วางภาพจาก Clipboard (Ctrl+V)", command=do_paste).pack(side="left")
            preview.pack(side="left", padx=10)
            win.bind("<Control-v>", do_paste)

        analysis_default, summary_default = rr.default_texts(rows)
        ttk.Label(frm, text=rw.ANALYSIS_HEADING + ":").grid(row=7, column=0, sticky="nw", pady=(12, 0))
        analysis_txt = tk.Text(frm, height=3, width=58, font=("TH Sarabun New", 14), wrap="word")
        analysis_txt.grid(row=7, column=1, columnspan=3, sticky="ew", pady=(12, 0))
        analysis_txt.insert("1.0", analysis_default)
        ttk.Label(frm, text=rw.SUMMARY_HEADING + ":").grid(row=8, column=0, sticky="nw", pady=(6, 0))
        summary_txt = tk.Text(frm, height=2, width=58, font=("TH Sarabun New", 14), wrap="word")
        summary_txt.grid(row=8, column=1, columnspan=3, sticky="ew", pady=(6, 0))
        summary_txt.insert("1.0", summary_default)
        if rows and not analysis_default:
            ttk.Label(frm, text=f"Ratio สูงสุด {max(r.ratio for r in rows):.2f} เกิน 1.00 — กรุณาเขียนผลวิเคราะห์เอง",
                      foreground=C_ERR).grid(row=9, column=1, columnspan=3, sticky="w")

        result = {"ok": False}

        def submit():
            result.update(ok=True, members=rr.parse_member_list(members_var.get()),
                          title=title_var.get().strip() if title_on.get() else "",
                          information=([{"topic": t, "status": sv.get(),
                                         "note": "" if nv.get() == blank else nv.get()}
                                        for t, sv, nv in info_rows] or True) if info_var.get() else False,
                          analysis=analysis_txt.get("1.0", "end").strip(),
                          summary=summary_txt.get("1.0", "end").strip(),
                          cover_author=cover_author_var.get().strip() if cover_author_on.get() else "",
                          author=author_var.get().strip(),
                          address=address_txt.get("1.0", "end").strip(),
                          camera=dict(rca.CAMERA_CHOICES).get(camera_var.get()))
            try:
                rw.save_header_fields(header_file, result["author"], result["address"])
            except OSError:
                pass                                   # remembering is a convenience only
            win.destroy()

        btns = ttk.Frame(win, padding=(16, 8, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=win.destroy).pack(side="right")
        ttk.Button(btns, text="สร้างเล่ม >>", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.send_input(text="q")
            return
        self.send_input(text=json.dumps({
            "members": result["members"], "title": result["title"], "information": result["information"],
            "analysis": result["analysis"], "summary": result["summary"],
            "author": result["author"], "address": result["address"],
            "cover_author": result["cover_author"], "camera": result["camera"],
            "ratio_image": image["path"]}, ensure_ascii=False))

    def _run_prompt(self, handler, line):
        self._prompt_open = True
        try:
            handler(line)
        finally:
            self._prompt_open = False

    def _handle_ok_cancel(self, line):
        """Popup with Thai ตกลง / ยกเลิก buttons (Windows' own message box would label
        them in the OS language). ตกลง -> "y", ยกเลิก or closing the window -> "n"."""
        win = tk.Toplevel(self.root)
        win.title("AUTOREPORT")
        win.transient(self.root)
        win.resizable(False, False)
        ttk.Label(win, text=line, padding=(20, 18, 20, 10), wraplength=420).pack()
        result = {"ans": "n"}

        def answer(a):
            result["ans"] = a
            win.destroy()
        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=lambda: answer("n")).pack(side="right")
        ok = ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=lambda: answer("y"))
        ok.pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", lambda: answer("n"))
        win.bind("<Return>", lambda _e: answer("y"))
        fit_popup(win)
        win.grab_set()
        ok.focus_set()
        win.wait_window()
        self.send_input(text=result["ans"])

    def _handle_yes_no(self, line):
        default_match = YES_NO_DEFAULT_RE.search(line)
        default_yes = default_match.group(1).lower() == "y" if default_match else True
        ans = messagebox.askyesno("ยืนยัน", line, default=messagebox.YES if default_yes else messagebox.NO)
        self.send_input(text="y" if ans else "n")

    def _handle_factor_prompt(self, line):
        # Fallback only: normally Live/Wind Load factors are answered from
        # the combined panel opened on "Factor Dead Load:" below.
        label = line.rstrip(":")
        val = simpledialog.askfloat("กรอกค่า Factor", label, parent=self.root)
        self.send_input(text="" if val is None else _fmt_num(val))

    def _handle_combined_factor_panel(self, line):
        """AUTO LOAD_FACTOR asks Dead/Live/Wind Load factors and Combination
        Type as 4 separate input() calls, one round at a time. Whether Live
        Load / Wind Load are even asked depends on what's in the model, and
        isn't known until each prompt actually appears. So: collect all 4
        values in one panel, answer the (already pending) Dead Load prompt
        immediately, and stage the rest keyed by their exact prompt text —
        each fires the instant that prompt shows up, with no extra popup."""
        win = tk.Toplevel(self.root)
        win.title("AUTO LOAD_FACTOR")
        win.transient(self.root)
        win.resizable(False, False)

        body = popup_body(win)
        ttk.Label(body, text="ติ๊กหน้า Load ที่จะใช้ แล้วกรอก Factor (ไม่ติ๊ก = ไม่นำมาใช้)",
                  padding=(16, 16, 16, 8)).pack(anchor="w")

        form = ttk.Frame(body, padding=(16, 0))
        form.pack(fill="x")

        # how many cases of each kind the script found ("  Wind Load : 2 Cases [...]")
        counts = {}
        for l in self._console_lines:
            m = DETECTED_CASES_RE.match(l)
            if m:
                counts[m.group(1)] = int(m.group(2))
        combo_var = tk.StringVar(value="0")
        rows = {}                                   # kind -> (use BooleanVar, factor StringVar)

        def add_row(r, kind, default_on):
            has_cases = counts.get(kind, 1) > 0     # unknown count: keep it usable
            on = tk.BooleanVar(value=default_on and has_cases)
            var = tk.StringVar(value="1")
            entry = ttk.Entry(form, textvariable=var, width=12)

            def sync(*_):
                entry.configure(state="normal" if on.get() else "disabled")
            ttk.Checkbutton(form, text=f"{kind} Load:", variable=on, width=14, command=sync,
                            state="normal" if has_cases else "disabled"
                            ).grid(row=r, column=0, sticky="w", pady=4)
            entry.grid(row=r, column=1, sticky="w", pady=4)
            if not has_cases:
                ttk.Label(form, text="(ไม่มีเคสในโมเดล)", foreground=C_MUTED).grid(row=r, column=2, sticky="w", padx=6)
            sync()
            rows[kind] = (on, var)
            return entry

        dl_entry = add_row(0, "Dead", True)
        add_row(1, "Live", True)
        add_row(2, "Wind", True)
        add_row(3, "Seismic", False)                # off by default: the old behaviour

        ttk.Label(form, text="Combination Type:", width=18).grid(row=4, column=0, sticky="w", pady=(10, 4))
        combo_frame = ttk.Frame(form)
        combo_frame.grid(row=4, column=1, sticky="w", pady=(10, 4))
        ttk.Radiobutton(combo_frame, text="ULS (0)", variable=combo_var, value="0").pack(side="left")
        ttk.Radiobutton(combo_frame, text="SLS (1)", variable=combo_var, value="1").pack(side="left", padx=(10, 0))

        result = {"ok": False}

        def submit():
            result["ok"] = True
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=16)
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=submit).pack(side="right", padx=6)

        win.protocol("WM_DELETE_WINDOW", cancel)
        win.bind("<Return>", lambda e: submit())
        dl_entry.focus_set()
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            # get_factor() has no "quit" input of its own — it just keeps
            # re-asking forever on empty input, which would reopen this same
            # panel right away. The only real way out here is to stop the run.
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        def parse(kind):
            on, var = rows[kind]
            s = var.get().strip()
            if not on.get() or not s:
                return "0"                          # unticked = not used
            try:
                return _fmt_num(float(s))
            except ValueError:
                return "0"

        self._staged_answers = {
            "Factor Live Load:": parse("Live"),
            "Factor Wind Load:": parse("Wind"),
            "Factor Seismic Load:": parse("Seismic"),
            COMBO_TYPE_PROMPT: combo_var.get(),
        }
        self.send_input(text=parse("Dead"))

    def _handle_combo_type_prompt(self, line):
        win = tk.Toplevel(self.root)
        win.title("เลือกประเภท Combination")
        win.transient(self.root)
        result = {"val": None}

        def pick(v):
            result["val"] = v
            win.destroy()

        ttk.Label(win, text=line, padding=16).pack()
        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack()
        ttk.Button(btns, text="ULS (0)", width=14, command=lambda: pick("0")).pack(side="left", padx=6)
        ttk.Button(btns, text="SLS (1)", width=14, command=lambda: pick("1")).pack(side="left", padx=6)
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        fit_popup(win)
        win.grab_set()
        win.wait_window()
        self.send_input(text=result["val"] if result["val"] is not None else "")

    def _handle_section_select(self, line):
        matches = self._extract_items(SECTION_ITEM_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        panel = SelectPanel(
            self.root, "เลือก Section", "เลือก section ที่ต้องการ verify (เลือกได้หลายรายการ)",
            matches,
            get_value=lambda m: m.group(1),
            get_label=lambda m: f"[{m.group(1):>2}]  {m.group(2):<28}  ({m.group(3)} bars)",
        )
        self.send_input(text=panel.result if panel.result is not None else "q")

    def _handle_delete_select(self, line):
        matches = self._extract_items(COMBO_ITEM_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        panel = SelectPanel(
            self.root, "เลือก Combination ที่จะลบ", "เลือก combination ที่ต้องการลบ (เลือกได้หลายรายการ)",
            matches,
            get_value=lambda m: m.group(1),
            get_label=lambda m: f"#{m.group(1):<5} {m.group(2):<5} {m.group(3)}",
        )
        self.send_input(text=panel.result if panel.result is not None else "q")

    def _handle_load_case_delete(self, line):
        matches = self._extract_items(LOAD_CASE_ITEM_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        panel = SelectPanel(
            self.root, "เลือก Load Case ที่จะลบ",
            "เลือก Load Case ที่ต้องการลบ (เลือกได้หลายรายการ) — คำเตือน: ถ้าเคสที่ลบถูกใช้อยู่ใน "
            "Combination ใด ๆ การลบอาจทำให้ Combination นั้นผิดพลาดหรือถูกลบตามไปด้วย",
            matches,
            get_value=lambda m: m.group(1),
            get_label=lambda m: f"#{m.group(1):<5} [{m.group(2):<10}] {m.group(3)}",
        )
        self.send_input(text=panel.result if panel.result is not None else "q")

    def _handle_kfg_combo_config(self, line):
        """auto_load_combination_kfg2566.py: one consolidated panel covering
        method (Strength/ASD, กฎกระทรวง 2566 ข้อ 6/7) + which combo groups to
        generate + which case(s) of each nature to use + an EDITABLE factor
        for every term of every formula (prefilled with the กฎกระทรวง 2566
        default, shown right under the method toggle, rebuilt when the
        method changes). Sends the whole configuration back as one JSON
        blob -- simpler and less fragile than a hand-rolled delimited
        string once there are this many editable numeric fields."""
        rows = self._extract_items(KFG_CASE_ROW_RE)
        if not rows:
            self._generic_text_popup(line)
            return
        try:
            import auto_load_combination_kfg2566 as kfg_mod
        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"โหลดโมดูลไม่สำเร็จ:\n{e}", parent=self.root)
            return

        by_kind = {"DL": [], "LL": [], "WL": [], "EQ": []}
        for m in rows:
            by_kind[m.group(1)].append((m.group(2), m.group(3)))  # (num_str, name)

        win = tk.Toplevel(self.root)
        win.title("ตั้งค่า Load Combination (กฎกระทรวง 2566)")
        win.transient(self.root)
        win.resizable(False, False)

        outer = ttk.Frame(popup_body(win), padding=16)
        outer.pack(fill="both", expand=True)

        METHOD_TH = {
            "STRENGTH": "วิธีกำลัง (ตัวคูณความต้านทานและน้ำหนักบรรทุก, ข้อ 7) — ULS",
            "ASD": "วิธีหน่วยแรงที่ยอมให้ (ข้อ 6) — SLS",
        }
        KEY_TH = {
            "DLLL": "DL+LL", "WIND_A": "ลม (ก)", "WIND_B": "ลม (ข)",
            "EQ_A": "แผ่นดินไหว (ก)", "EQ_B": "แผ่นดินไหว (ข)", "EQ_C": "แผ่นดินไหว (ค)",
        }

        row = 0
        ttk.Label(outer, text="วิธีออกแบบ:", font=("Segoe UI", 10, "bold")
                  ).grid(row=row, column=0, columnspan=4, sticky="w")
        row += 1
        method_var = tk.StringVar(value="STRENGTH")
        method_frame = ttk.Frame(outer)
        method_frame.grid(row=row, column=0, columnspan=4, sticky="w")
        ttk.Radiobutton(method_frame, text=METHOD_TH["STRENGTH"], variable=method_var,
                        value="STRENGTH").pack(anchor="w")
        ttk.Radiobutton(method_frame, text=METHOD_TH["ASD"], variable=method_var,
                        value="ASD").pack(anchor="w")
        row += 1

        # Editable factor grid, one row per formula template, rebuilt per
        # method (each method keeps its own StringVars so switching back
        # and forth preserves whatever the user already edited).
        formula_frame = ttk.Frame(outer)
        formula_frame.grid(row=row, column=0, columnspan=4, sticky="w", pady=(4, 12))
        row += 1
        factor_vars = {}  # {method: {template_key: {symbol: StringVar}}}
        method_subframes = {}
        for method_key, templates in kfg_mod.COMBO_TEMPLATES.items():
            sub = ttk.Frame(formula_frame)
            method_subframes[method_key] = sub
            factor_vars[method_key] = {}
            for r, tmpl in enumerate(templates):
                ttk.Label(sub, text=KEY_TH.get(tmpl["key"], tmpl["key"]), width=16
                          ).grid(row=r, column=0, sticky="w", pady=1)
                factor_vars[method_key][tmpl["key"]] = {}
                col = 1
                for symbol, default_val in tmpl["terms"]:
                    ttk.Label(sub, text=symbol + " =").grid(row=r, column=col, sticky="e")
                    var = tk.StringVar(value=f"{default_val:g}")
                    ttk.Entry(sub, textvariable=var, width=7).grid(row=r, column=col + 1, sticky="w", padx=(2, 10))
                    factor_vars[method_key][tmpl["key"]][symbol] = var
                    col += 2

        def show_method(*_):
            for k, sub in method_subframes.items():
                if k == method_var.get():
                    sub.grid(row=0, column=0, sticky="w")
                else:
                    sub.grid_remove()
        method_var.trace_add("write", show_method)
        show_method()

        ttk.Separator(outer, orient="horizontal").grid(row=row, column=0, columnspan=4, sticky="ew", pady=(0, 10))
        row += 1

        dlll_var = tk.BooleanVar(value=True)
        wind_var = tk.BooleanVar(value=bool(by_kind["WL"]))
        seismic_var = tk.BooleanVar(value=bool(by_kind["EQ"]))
        ttk.Checkbutton(outer, text="DL + LL", variable=dlll_var).grid(row=row, column=0, sticky="w")
        row += 1
        ttk.Checkbutton(outer, text="+ ลม (Wind)", variable=wind_var,
                        state="normal" if by_kind["WL"] else "disabled").grid(row=row, column=0, sticky="w")
        row += 1
        ttk.Checkbutton(outer, text="+ แผ่นดินไหว (Seismic)", variable=seismic_var,
                        state="normal" if by_kind["EQ"] else "disabled").grid(row=row, column=0, sticky="w")
        row += 1

        ttk.Separator(outer, orient="horizontal").grid(row=row, column=0, columnspan=4, sticky="ew", pady=10)
        row += 1

        def make_multiselect(col, r, title, items, height=4):
            ttk.Label(outer, text=title).grid(row=r, column=col, sticky="w")
            frame = ttk.Frame(outer)
            frame.grid(row=r + 1, column=col, sticky="nsew", padx=(0, 10))
            lb = tk.Listbox(frame, selectmode="extended", font=("Consolas", 9),
                             height=min(max(len(items), 1), height), width=26, exportselection=False)
            lb.pack(side="left", fill="both", expand=True)
            sb = ttk.Scrollbar(frame, command=lb.yview)
            sb.pack(side="right", fill="y")
            lb["yscrollcommand"] = sb.set
            for num, nm in items:
                lb.insert("end", f"{num} - {nm}")
            if items:
                lb.selection_set(0, "end")  # default: select all
            return lb

        dl_lb = make_multiselect(0, row, "Dead Load cases:", by_kind["DL"])
        ll_lb = make_multiselect(1, row, "Live Load cases:", by_kind["LL"])
        wl_lb = make_multiselect(2, row, "Wind cases:", by_kind["WL"])
        eq_lb = make_multiselect(3, row, "Seismic cases:", by_kind["EQ"])
        row += 2

        result = {"ok": False}

        def submit():
            result["ok"] = True
            result["method"] = method_var.get()
            groups = []
            if dlll_var.get():
                groups.append("DLLL")
            if wind_var.get() and by_kind["WL"]:
                groups.append("WIND")
            if seismic_var.get() and by_kind["EQ"]:
                groups.append("SEISMIC")
            result["groups"] = groups
            result["dl_nums"] = [by_kind["DL"][i][0] for i in dl_lb.curselection()]
            result["ll_nums"] = [by_kind["LL"][i][0] for i in ll_lb.curselection()]
            result["wl_nums"] = [by_kind["WL"][i][0] for i in wl_lb.curselection()] if wind_var.get() else []
            result["eq_nums"] = [by_kind["EQ"][i][0] for i in eq_lb.curselection()] if seismic_var.get() else []

            method = method_var.get()
            factors = {}
            for tmpl in kfg_mod.COMBO_TEMPLATES.get(method, []):
                key = tmpl["key"]
                factors[key] = {}
                for symbol, default_val in tmpl["terms"]:
                    var = factor_vars[method][key][symbol]
                    try:
                        factors[key][symbol] = float(var.get())
                    except ValueError:
                        factors[key][symbol] = default_val
            result["factors"] = factors
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="สร้าง Combination >>", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", cancel)
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        if not result["groups"]:
            messagebox.showinfo("ไม่ได้เลือกกลุ่ม", "กรุณาติ๊กอย่างน้อย 1 กลุ่ม (DL+LL / ลม / แผ่นดินไหว)",
                                 parent=self.root)
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return
        if not result["dl_nums"]:
            messagebox.showinfo("ไม่ได้เลือก Dead Load", "กรุณาเลือก Dead Load case อย่างน้อย 1 รายการ",
                                 parent=self.root)
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        answer = json.dumps({
            "method": result["method"],
            "groups": result["groups"],
            "dl_nums": [int(x) for x in result["dl_nums"]],
            "ll_nums": [int(x) for x in result["ll_nums"]],
            "wl_nums": [int(x) for x in result["wl_nums"]],
            "eq_nums": [int(x) for x in result["eq_nums"]],
            "factors": result["factors"],
        }, ensure_ascii=False)
        self.send_input(text=answer)

    def _handle_asce_combo_config(self, line):
        """auto_load_combination_asce7.py: method (LRFD / ASD), an editable factor for
        every term of every ASCE 7-16 equation, S_DS for Ev, the groups to build and
        the cases of each kind. Robot has no Roof Live nature, so Lr is picked from the
        Live cases (a case picked as Lr is left out of L). Answers with one JSON blob."""
        import auto_load_combination_asce7 as asce
        rows = self._extract_items(ASCE_CASE_ROW_RE)
        if not rows:
            self._generic_text_popup(line)
            return
        by_kind = {"DL": [], "LL": [], "SN": [], "WL": [], "EQ": []}
        for m in rows:
            by_kind[m.group(1)].append((m.group(2), m.group(3)))

        win = tk.Toplevel(self.root)
        win.title("ตั้งค่า Load Combination (ASCE 7-16)")
        win.transient(self.root)
        outer = ttk.Frame(popup_body(win), padding=16)
        outer.pack(fill="both", expand=True)
        row = 0
        ttk.Label(outer, text="วิธีออกแบบ:", font=(FONT, 10, "bold")).grid(row=row, column=0, columnspan=3, sticky="w")
        row += 1
        method_var = tk.StringVar(value="LRFD")
        mf = ttk.Frame(outer)
        mf.grid(row=row, column=0, columnspan=3, sticky="w")
        ttk.Radiobutton(mf, text="LRFD — Strength Design (ASCE 7-16 ข้อ 2.3) — ULS",
                        variable=method_var, value="LRFD").pack(anchor="w")
        ttk.Radiobutton(mf, text="ASD — Allowable Stress Design (ASCE 7-16 ข้อ 2.4) — SLS",
                        variable=method_var, value="ASD").pack(anchor="w")
        row += 1
        ttk.Label(outer, text="X = Lr หรือ S (ทีละเคส)   ·   Ev = 0.2·SDS·D รวมเข้ากับ factor ของ D",
                  foreground=C_MUTED).grid(row=row, column=0, columnspan=3, sticky="w", pady=(6, 0))
        row += 1

        formula_frame = ttk.Frame(outer)
        formula_frame.grid(row=row, column=0, columnspan=3, sticky="w", pady=(4, 8))
        row += 1
        factor_vars, subframes = {}, {}
        for mkey, templates in asce.COMBO_TEMPLATES.items():
            sub = ttk.Frame(formula_frame)
            subframes[mkey] = sub
            factor_vars[mkey] = {}
            for r, t in enumerate(templates):
                ttk.Label(sub, text=f"{t['key']}  {t['label']}", width=34).grid(row=r, column=0, sticky="w", pady=1)
                factor_vars[mkey][t["key"]] = {}
                col = 1
                for sym, val in t["terms"]:
                    ttk.Label(sub, text=sym + " =").grid(row=r, column=col, sticky="e")
                    var = tk.StringVar(value=f"{val:g}")
                    ttk.Entry(sub, textvariable=var, width=6).grid(row=r, column=col + 1, sticky="w", padx=(2, 8))
                    factor_vars[mkey][t["key"]][sym] = var
                    col += 2

        def show_method(*_):
            for k, sub in subframes.items():
                if k == method_var.get():
                    sub.grid(row=0, column=0, sticky="w")
                else:
                    sub.grid_remove()
        method_var.trace_add("write", show_method)
        show_method()

        sds_row = ttk.Frame(outer)
        sds_row.grid(row=row, column=0, columnspan=3, sticky="w")
        ttk.Label(sds_row, text="SDS (สำหรับ Ev; 0 = ไม่คิด Ev):").pack(side="left")
        remembered = [m.group(1) for m in map(ASCE_SDS_RE.match, self._console_lines) if m]
        sds_var = tk.StringVar(value=remembered[-1] if remembered else "0")
        ttk.Entry(sds_row, textvariable=sds_var, width=8).pack(side="left", padx=6)
        ttk.Label(sds_row, foreground=C_MUTED,
                  text="(ค่าจาก AUTO SEISMIC ของโมเดลนี้ — แก้ได้)" if remembered
                  else "(ยังไม่มีค่าจาก AUTO SEISMIC ของโมเดลนี้)").pack(side="left")
        row += 1
        ttk.Separator(outer, orient="horizontal").grid(row=row, column=0, columnspan=3, sticky="ew", pady=10)
        row += 1

        grav_var = tk.BooleanVar(value=True)
        wind_var = tk.BooleanVar(value=bool(by_kind["WL"]))
        eq_var = tk.BooleanVar(value=bool(by_kind["EQ"]))
        gf = ttk.Frame(outer)
        gf.grid(row=row, column=0, columnspan=3, sticky="w")
        ttk.Checkbutton(gf, text="Gravity (D, L, Lr/S)", variable=grav_var).pack(side="left")
        ttk.Checkbutton(gf, text="+ Wind", variable=wind_var,
                        state="normal" if by_kind["WL"] else "disabled").pack(side="left", padx=12)
        ttk.Checkbutton(gf, text="+ Seismic", variable=eq_var,
                        state="normal" if by_kind["EQ"] else "disabled").pack(side="left")
        row += 1
        ttk.Separator(outer, orient="horizontal").grid(row=row, column=0, columnspan=3, sticky="ew", pady=10)
        row += 1

        def multiselect(col, r, title, items, select_all=True):
            ttk.Label(outer, text=title).grid(row=r, column=col, sticky="w")
            frame = ttk.Frame(outer)
            frame.grid(row=r + 1, column=col, sticky="nsew", padx=(0, 10), pady=(0, 8))
            lb = tk.Listbox(frame, selectmode="extended", font=("Consolas", 9),
                            height=min(max(len(items), 1), 4), width=26, exportselection=False)
            lb.pack(side="left", fill="both", expand=True)
            sb = ttk.Scrollbar(frame, command=lb.yview)
            sb.pack(side="right", fill="y")
            lb["yscrollcommand"] = sb.set
            for num, nm in items:
                lb.insert("end", f"{num} - {nm}")
            if items and select_all:
                lb.selection_set(0, "end")
            return lb

        dl_lb = multiselect(0, row, "Dead (D):", by_kind["DL"])
        ll_lb = multiselect(1, row, "Live (L):", by_kind["LL"])
        lr_lb = multiselect(2, row, "Roof Live (Lr) — เลือกจาก Live:", by_kind["LL"], select_all=False)
        row += 2
        sn_lb = multiselect(0, row, "Snow (S):", by_kind["SN"])
        wl_lb = multiselect(1, row, "Wind (W):", by_kind["WL"])
        eq_lb = multiselect(2, row, "Seismic (Eh):", by_kind["EQ"])
        row += 2

        result = {"ok": False}

        def nums(lb, kind):
            return [int(by_kind[kind][i][0]) for i in lb.curselection()]

        def submit():
            method = method_var.get()
            factors = {}
            for t in asce.COMBO_TEMPLATES[method]:
                factors[t["key"]] = {}
                for sym, val in t["terms"]:
                    try:
                        factors[t["key"]][sym] = float(factor_vars[method][t["key"]][sym].get())
                    except ValueError:
                        factors[t["key"]][sym] = val
            try:
                sds = float(sds_var.get() or 0)
            except ValueError:
                sds = 0.0
            lr = nums(lr_lb, "LL")
            groups = [g for g, on in (("GRAVITY", grav_var.get()),
                                      ("WIND", wind_var.get() and bool(by_kind["WL"])),
                                      ("SEISMIC", eq_var.get() and bool(by_kind["EQ"]))) if on]
            result.update(ok=True, cfg={
                "method": method, "groups": groups,
                "dl_nums": nums(dl_lb, "DL"),
                "ll_nums": [n for n in nums(ll_lb, "LL") if n not in lr],
                "lr_nums": lr, "sn_nums": nums(sn_lb, "SN"),
                "wl_nums": nums(wl_lb, "WL") if wind_var.get() else [],
                "eq_nums": nums(eq_lb, "EQ") if eq_var.get() else [],
                "sds": sds, "factors": factors})
            win.destroy()

        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=win.destroy).pack(side="right")
        ttk.Button(btns, text="สร้าง Combination >>", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", win.destroy)
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        cfg = result.get("cfg")
        problem = None
        if not result["ok"]:
            problem = ""
        elif not cfg["groups"]:
            problem = "กรุณาติ๊กอย่างน้อย 1 กลุ่ม (Gravity / Wind / Seismic)"
        elif not cfg["dl_nums"]:
            problem = "กรุณาเลือก Dead Load case อย่างน้อย 1 รายการ"
        if problem is not None:
            if problem:
                messagebox.showinfo("ASCE 7-16", problem, parent=self.root)
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return
        self.send_input(text=json.dumps(cfg, ensure_ascii=False))

    def _handle_level_exclude(self, line):
        """auto_seismic_mayp.py review_story_levels() -- multi-select which
        detected Z-levels to drop before they're treated as building floors
        (base level is excluded by default even with nothing else picked)."""
        matches = self._extract_items(STORY_ROW_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        panel = SelectPanel(
            self.root, "เลือกระดับที่จะตัดออก",
            "เลือกระดับ (Z) ที่ไม่ใช่ชั้นอาคาร เช่น ฐานราก/จุดพิเศษ เพื่อตัดออกจากการคำนวณ "
            "(ระดับฐานต่ำสุดจะถูกตัดออกอัตโนมัติเสมอ ไม่ต้องเลือกก็ได้)",
            matches,
            get_value=lambda m: m.group(1),
            get_label=lambda m: f"#{m.group(1):<3} Z={m.group(2):>8}  h={m.group(3):>8}  {m.group(4)} nodes",
        )
        self.send_input(text=panel.result if panel.result is not None else "")

    def _handle_seismic_mega_panel(self, line):
        """AUTO SEISMIC: every input on one screen instead of a step-by-step
        wizard (ชั้นอาคาร/น้ำหนัก, ที่ตั้งไซต์, ประเภทชั้นดิน, ประเภทความสำคัญ,
        ระบบโครงสร้าง, วัสดุ, คาบการสั่น T) so everything is visible and
        editable together before anything is sent.

        Mechanism: this fires on LEVEL_EXCLUDE_PROMPT (the first prompt the
        script ever asks), which stays a real, individually-answered prompt;
        every OTHER answer computed here is pre-staged --
        self._staged_answers for the fixed-text prompts (STORY_WEIGHTS /
        SITE_SELECT / the 4 CHOICE prompts), and self._staged_float_value
        for the T-period prompt (its text embeds a computed default so it
        can't be exact-text staged like the others -- see FLOAT_PROMPT_RE's
        wildcard handling in _maybe_prompt). Each staged answer fires the
        instant its prompt actually appears, with no further popups, unless
        the script re-prompts for some reason (bad input etc.) -- that always
        falls through to the individual per-prompt handlers as a fallback,
        since a retry's text was never staged."""
        matches = self._extract_items(STORY_ROW_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        try:
            import win32com.client
            import auto_seismic_mayp as seismic_mod
            import mayp1301_calc
            import mayp1301_data as data_mod
        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"โหลดโมดูลไม่สำเร็จ:\n{e}", parent=self.root)
            return

        win = tk.Toplevel(self.root)
        win.title("AUTO SEISMIC (มยผ.1301-61) — กรอกค่าทั้งหมดในหน้าเดียว")
        win.transient(self.root)
        win.resizable(False, False)

        outer = ttk.Frame(popup_body(win), padding=16)
        outer.pack(fill="both", expand=True)

        def section_title(text, r):
            ttk.Label(outer, text=text, font=("Segoe UI", 10, "bold")
                      ).grid(row=r, column=0, columnspan=6, sticky="w", pady=(10 if r else 0, 4))
            return r + 1

        row = section_title("ชั้นอาคาร (ติ๊ก \"ตัดออก\" สำหรับฐาน/จุดที่ไม่ใช่ชั้นจริง)", 0)
        for c, h in enumerate(["#", "Z (m)", "h (m)", "nodes", "ตัดออก", "W (kN)"]):
            ttk.Label(outer, text=h, font=("Segoe UI", 9, "bold")).grid(row=row, column=c, padx=4)
        row += 1

        exclude_vars = []   # [(idx_str, BooleanVar)]
        weight_vars = []    # [StringVar] same order as matches
        weight_entries = []
        for m in matches:
            idx, z, h, nnodes = m.group(1), m.group(2), m.group(3), m.group(4)
            ttk.Label(outer, text=idx).grid(row=row, column=0)
            ttk.Label(outer, text=z).grid(row=row, column=1)
            ttk.Label(outer, text=h).grid(row=row, column=2)
            ttk.Label(outer, text=nnodes).grid(row=row, column=3)
            exvar = tk.BooleanVar(value=(idx == "0"))
            ttk.Checkbutton(outer, variable=exvar).grid(row=row, column=4)
            wvar = tk.StringVar()
            we = ttk.Entry(outer, textvariable=wvar, width=10)
            we.grid(row=row, column=5, padx=4, pady=1)
            if exvar.get():
                we.configure(state="disabled")

            def make_toggle(exvar=exvar, we=we):
                def toggle(*_):
                    we.configure(state="disabled" if exvar.get() else "normal")
                return toggle
            exvar.trace_add("write", make_toggle())

            exclude_vars.append((idx, exvar))
            weight_vars.append(wvar)
            weight_entries.append(we)
            row += 1

        def active_story_rows():
            """(idx, exvar, wvar, match) สำหรับแถวที่ไม่ได้ติ๊กตัดออก"""
            return [(idx, ev, wv, m) for (idx, ev), wv, m in
                    zip(exclude_vars, weight_vars, matches) if not ev.get()]

        def pull_weights():
            try:
                robot = _ensure_dispatch_robot()
                _ = robot.Project.Structure
            except Exception as e:
                messagebox.showerror("ต่อ Robot ไม่ได้", f"กรุณาเปิด Robot Structural Analysis ก่อน\n({e})", parent=win)
                return
            active = active_story_rows()
            active_matches = [m for *_, m in active]
            story_levels = self._match_fresh_levels(seismic_mod, robot, active_matches, win)
            if story_levels is None:
                return
            dl_cases = seismic_mod.list_simple_cases_by_nature(robot, win32com.client.constants.I_CN_PERMANENT)
            ll_cases = seismic_mod.list_simple_cases_by_nature(robot, win32com.client.constants.I_CN_EXPLOATATION)
            if not dl_cases:
                messagebox.showinfo("ไม่พบเคส Dead Load",
                                     "ไม่พบ Load Case ที่มี Nature = Dead ในโมเดล — กรุณากรอกน้ำหนักเอง", parent=win)
                return
            selection = self._ask_dl_ll_selection(win, dl_cases, ll_cases)
            if selection is None:
                return
            dl_nums, ll_nums, pct = selection
            try:
                totals = self._sum_weights_for_levels(
                    robot, seismic_mod, win32com.client, dl_nums, ll_nums, pct, story_levels)
            except Exception as e:
                messagebox.showerror("ดึงข้อมูลไม่สำเร็จ", str(e), parent=win)
                return
            for (_, _, wv, _), val in zip(active, totals):
                wv.set(f"{val:.2f}")
            messagebox.showinfo("ดึงข้อมูลแล้ว",
                                 self._weight_sources_note() + "\nตรวจสอบ/แก้ไขค่าก่อนกด \"สร้างแรงแผ่นดินไหว\"",
                                 parent=win)

        ttk.Button(outer, text="ดึงจาก Robot...", command=pull_weights).grid(
            row=row, column=0, columnspan=3, sticky="w", pady=(4, 0))
        row += 1

        # ---- site location ----
        row = section_title("ที่ตั้งไซต์", row)
        db = data_mod.load_ss_s1_table()
        provinces = sorted(db.keys())
        mode_var = tk.StringVar(value="NW")
        ttk.Radiobutton(outer, text="ทั่วประเทศ", variable=mode_var, value="NW"
                        ).grid(row=row, column=0, columnspan=2, sticky="w")
        ttk.Radiobutton(outer, text="แอ่งกรุงเทพฯ", variable=mode_var, value="BKK"
                        ).grid(row=row, column=2, columnspan=2, sticky="w")
        row += 1
        ttk.Label(outer, text="จังหวัด:").grid(row=row, column=0, sticky="w")
        prov_var = tk.StringVar()
        prov_combo = ttk.Combobox(outer, textvariable=prov_var, values=provinces, state="readonly", width=20)
        prov_combo.grid(row=row, column=1, columnspan=2, sticky="w")
        ttk.Label(outer, text="อำเภอ:").grid(row=row, column=3, sticky="w")
        amp_var = tk.StringVar()
        amp_combo = ttk.Combobox(outer, textvariable=amp_var, values=[], state="readonly", width=18)
        amp_combo.grid(row=row, column=4, columnspan=2, sticky="w")
        row += 1
        ttk.Label(outer, text="โซนแอ่งกรุงเทพฯ:").grid(row=row, column=0, sticky="w")
        zone_var = tk.StringVar()
        zone_combo = ttk.Combobox(outer, textvariable=zone_var, state="readonly", width=8,
                                   values=[str(i) for i in range(1, 11)])
        zone_combo.grid(row=row, column=1, sticky="w")
        row += 1
        ttk.Label(outer, text="ประเภทชั้นดิน:").grid(row=row, column=0, sticky="w")
        site_class_var = tk.StringVar()
        site_class_combo = ttk.Combobox(outer, textvariable=site_class_var, state="readonly", width=48,
                                         values=[data_mod.SITE_CLASS_LABELS[s] for s in data_mod.SITE_CLASSES])
        site_class_combo.grid(row=row, column=1, columnspan=5, sticky="w")
        row += 1

        def on_prov_change(*_):
            amps = sorted(db.get(prov_var.get(), {}).keys())
            amp_combo["values"] = amps
            amp_var.set(amps[0] if amps else "")
        prov_combo.bind("<<ComboboxSelected>>", on_prov_change)
        if provinces:
            prov_combo.current(0)
            on_prov_change()
        zone_combo.current(0)
        site_class_combo.current(data_mod.SITE_CLASSES.index("D"))

        def sync_site_mode(*_):
            nw = mode_var.get() == "NW"
            prov_combo.configure(state="readonly" if nw else "disabled")
            amp_combo.configure(state="readonly" if nw else "disabled")
            zone_combo.configure(state="disabled" if nw else "readonly")
            site_class_combo.configure(state="readonly" if nw else "disabled")
        mode_var.trace_add("write", sync_site_mode)
        sync_site_mode()

        # ---- design parameters ----
        row = section_title("พารามิเตอร์ออกแบบ", row)
        ttk.Label(outer, text="ประเภทความสำคัญอาคาร:").grid(row=row, column=0, sticky="w")
        occ_keys = ["I", "II", "III", "IV"]
        occ_var = tk.StringVar()
        occ_combo = ttk.Combobox(outer, textvariable=occ_var, state="readonly", width=20,
                                  values=[data_mod.OCCUPANCY_SHORT_LABELS[k] for k in occ_keys])
        occ_combo.grid(row=row, column=1, sticky="w")
        occ_combo.current(1)
        row += 1
        occ_hint = ttk.Label(outer, text="", foreground="#666666", wraplength=440)
        occ_hint.grid(row=row, column=1, columnspan=5, sticky="w")
        row += 1

        def update_occ_hint(*_):
            k = occ_keys[occ_combo.current()]
            occ_hint.configure(text="ตัวอย่างอาคาร: " + data_mod.OCCUPANCY_DESCRIPTIONS[k])
        occ_combo.bind("<<ComboboxSelected>>", update_occ_hint)
        update_occ_hint()

        ttk.Label(outer, text="ระบบโครงสร้างต้านแรงด้านข้าง:").grid(row=row, column=0, sticky="w")
        sys_var = tk.StringVar()
        sys_combo = ttk.Combobox(outer, textvariable=sys_var, state="readonly", width=48,
                                  values=[label for label, r, o0, cd in data_mod.STRUCTURAL_SYSTEMS])
        sys_combo.grid(row=row, column=1, columnspan=5, sticky="w")
        sys_combo.current(0)
        row += 1
        sys_hint = ttk.Label(outer, text="", foreground="#666666")
        sys_hint.grid(row=row, column=1, columnspan=5, sticky="w")
        row += 1

        def update_sys_hint(*_):
            _, r_val, o0_val, cd_val = data_mod.STRUCTURAL_SYSTEMS[sys_combo.current()]
            sys_hint.configure(text=f"R = {r_val:g}   Ω0 = {o0_val:g}   Cd = {cd_val:g}")
        sys_combo.bind("<<ComboboxSelected>>", update_sys_hint)
        update_sys_hint()

        ttk.Label(outer, text="วัสดุโครงสร้างหลัก:").grid(row=row, column=0, sticky="w")
        mat_var = tk.StringVar(value="RC")
        mat_frame = ttk.Frame(outer)
        mat_frame.grid(row=row, column=1, columnspan=5, sticky="w")
        ttk.Radiobutton(mat_frame, text="RC (T=0.02H)", variable=mat_var, value="RC").pack(side="left")
        ttk.Radiobutton(mat_frame, text="เหล็ก (T=0.03H)", variable=mat_var, value="STEEL").pack(side="left", padx=(10, 0))
        row += 1

        ttk.Label(outer, text="คาบการสั่นพื้นฐาน T (วินาที):").grid(row=row, column=0, sticky="w")
        t_var = tk.StringVar()
        ttk.Entry(outer, textvariable=t_var, width=12).grid(row=row, column=1, sticky="w")
        t_hint = ttk.Label(outer, text="", foreground="#666666")
        t_hint.grid(row=row, column=2, columnspan=4, sticky="w")
        row += 1

        def building_height():
            hs = [float(m.group(3)) for (idx, ev), m in zip(exclude_vars, matches) if not ev.get()]
            return max(hs) if hs else 0.0

        def recompute_t_default(*_):
            h = building_height()
            default = mayp1301_calc.fundamental_period_method_a(h, mat_var.get())
            default_str = f"{default:.4f}"
            t_hint.configure(text=f"ค่าเริ่มต้น (วิธี ก, H={h:.2f} m) = {default_str} s")
            if not t_var.get().strip() or t_var.get() == getattr(recompute_t_default, "_last_auto", None):
                t_var.set(default_str)
                recompute_t_default._last_auto = default_str

        mat_var.trace_add("write", recompute_t_default)
        for _, ev in exclude_vars:
            ev.trace_add("write", recompute_t_default)
        recompute_t_default()

        # ---- submit ----
        # IMPORTANT: every widget/StringVar read must happen INSIDE submit(),
        # before win.destroy() runs -- ttk widgets raise TclError if you read
        # them (even .current() on a Combobox) after the window that owns
        # them is destroyed. Stash plain Python values in result{} instead
        # of touching any widget again after wait_window() returns.
        result = {"ok": False}

        def submit():
            result["ok"] = True
            result["exclude_answer"] = ",".join(idx for idx, ev in exclude_vars if ev.get())
            result["weight_vals"] = [wv.get().strip() or "0" for (idx, ev), wv in
                                      zip(exclude_vars, weight_vars) if not ev.get()]
            result["mode"] = mode_var.get()
            result["province"] = prov_var.get()
            result["amphoe"] = amp_var.get()
            result["zone"] = zone_var.get()
            result["site_class_idx"] = site_class_combo.current()
            result["occ_idx"] = occ_combo.current()
            result["sys_idx"] = sys_combo.current()
            result["material"] = mat_var.get()
            result["t_value"] = t_var.get().strip()
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=(16, 0, 16, 16))
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="สร้างแรงแผ่นดินไหว >>", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", cancel)
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        story_weights_answer = ",".join(result["weight_vals"])
        if result["mode"] == "NW":
            site_answer = f"NW|{result['province']}|{result['amphoe']}"
        else:
            site_answer = f"BKK|{result['zone']}"

        staged = {
            STORY_WEIGHTS_PROMPT: story_weights_answer,
            SITE_SELECT_PROMPT: site_answer,
            OCCUPANCY_CHOICE_PROMPT: str(result["occ_idx"] + 1),
            STRUCTURAL_SYSTEM_CHOICE_PROMPT: str(result["sys_idx"] + 1),
            MATERIAL_CHOICE_PROMPT: "1" if result["material"] == "RC" else "2",
        }
        if result["mode"] == "NW":
            staged[SITE_CLASS_CHOICE_PROMPT] = str(result["site_class_idx"] + 1)
        self._staged_answers.update(staged)
        self._staged_float_value = result["t_value"] or None

        self.send_input(text=result["exclude_answer"])

    def _handle_generic_choice(self, line):
        """Generic single-select Panel for ANY auto_seismic_mayp.py
        choose_from_list() prompt (site class, occupancy category,
        structural system, material, ...). Triggered by the shared
        CHOICE_PROMPT_SUFFIX marker, so this one handler automatically
        covers every current and future choose_from_list() call site --
        no new handler needed when the script adds another choice list."""
        matches = self._extract_items(CHOICE_ITEM_RE)
        if not matches:
            self._generic_text_popup(line)
            return
        title = line[: -len(CHOICE_PROMPT_SUFFIX)].strip() or "เลือกรายการ"

        win = tk.Toplevel(self.root)
        win.title(title)
        win.transient(self.root)
        win.resizable(False, False)

        ttk.Label(win, text=title, padding=(16, 16, 16, 8), wraplength=440,
                  font=("Segoe UI", 10, "bold")).pack(anchor="w")

        list_frame = ttk.Frame(win, padding=(16, 0))
        list_frame.pack(fill="both", expand=True)
        listbox = tk.Listbox(list_frame, selectmode="browse", font=("Consolas", 10),
                              height=min(len(matches), 15), width=64,
                              exportselection=False)
        listbox.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(list_frame, command=listbox.yview)
        sb.pack(side="right", fill="y")
        listbox["yscrollcommand"] = sb.set
        for m in matches:
            listbox.insert("end", f"{m.group(1)}.  {m.group(2)}")
        listbox.selection_set(0)

        result = {"val": None}

        def submit():
            sel = listbox.curselection()
            if sel:
                result["val"] = matches[sel[0]].group(1)
            win.destroy()

        def cancel():
            result["val"] = None
            win.destroy()

        btns = ttk.Frame(win, padding=16)
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=submit).pack(side="right", padx=6)

        win.protocol("WM_DELETE_WINDOW", cancel)
        listbox.bind("<Double-Button-1>", lambda e: submit())
        win.bind("<Return>", lambda e: submit())
        listbox.focus_set()
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if result["val"] is None:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return
        self.send_input(text=result["val"])

    def _handle_float_prompt(self, line):
        """Generic Panel for ANY auto_seismic_mayp.py ask_float() call that
        has a default value (e.g. คาบการสั่นพื้นฐาน T, prefilled from the
        มยผ. Method A estimate). Triggered by FLOAT_PROMPT_RE, so any future
        ask_float(..., default=...) call is covered automatically."""
        m = FLOAT_PROMPT_RE.match(line)
        if not m:
            self._generic_text_popup(line)
            return
        label, default_str = m.group(1), m.group(2)

        win = tk.Toplevel(self.root)
        win.title("กรอกค่า")
        win.transient(self.root)
        win.resizable(False, False)

        ttk.Label(win, text=label, padding=(16, 16, 16, 8), wraplength=440
                  ).pack(anchor="w")

        form = ttk.Frame(win, padding=(16, 0))
        form.pack(fill="x")
        val_var = tk.StringVar(value=default_str)
        entry = ttk.Entry(form, textvariable=val_var, width=20)
        entry.pack(anchor="w")
        ttk.Label(form, text=f"ค่าเริ่มต้น (จากการคำนวณ): {default_str}",
                  foreground="#666666").pack(anchor="w", pady=(4, 0))

        result = {"ok": False}

        def submit():
            result["ok"] = True
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=16)
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=submit).pack(side="right", padx=6)

        win.protocol("WM_DELETE_WINDOW", cancel)
        win.bind("<Return>", lambda e: submit())
        entry.select_range(0, "end")
        entry.focus_set()
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return
        val = val_var.get().strip()
        self.send_input(text=val if val else default_str)

    def _handle_story_weights(self, line):
        """auto_seismic_mayp.py prints one '#N Z=.. h=.. nodes=..' row per
        floor then asks for all weights at once as a comma-separated line.
        Show every floor as its own entry field in a single Panel instead."""
        matches = self._extract_items(STORY_ROW_RE)
        if not matches:
            self._generic_text_popup(line)
            return

        win = tk.Toplevel(self.root)
        win.title("น้ำหนักประสิทธิผลของแต่ละชั้น (มยผ.1301-61)")
        win.transient(self.root)
        win.resizable(False, False)

        body = popup_body(win)
        ttk.Label(body, text="ใส่น้ำหนักประสิทธิผลของแต่ละชั้น (Effective Seismic Weight, kN)",
                  padding=(16, 16, 16, 8)).pack(anchor="w")

        form = ttk.Frame(body, padding=(16, 0))
        form.pack()
        headers = ["ชั้น", "Z (m)", "สูงจากฐาน (m)", "#nodes", "W (kN)"]
        for c, h in enumerate(headers):
            ttk.Label(form, text=h, font=("Segoe UI", 9, "bold")).grid(
                row=0, column=c, padx=6, pady=(0, 4))

        entries = []
        entry_widgets = []
        for r, m in enumerate(matches, start=1):
            idx, z, h, nnodes = m.group(1), m.group(2), m.group(3), m.group(4)
            ttk.Label(form, text=idx).grid(row=r, column=0, pady=2)
            ttk.Label(form, text=z).grid(row=r, column=1, pady=2)
            ttk.Label(form, text=h).grid(row=r, column=2, pady=2)
            ttk.Label(form, text=nnodes).grid(row=r, column=3, pady=2)
            var = tk.StringVar()
            e = ttk.Entry(form, textvariable=var, width=12)
            e.grid(row=r, column=4, padx=6, pady=2)
            entries.append(var)
            entry_widgets.append(e)

        result = {"ok": False}

        def submit():
            result["ok"] = True
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=16)
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        ttk.Button(btns, text="ดึงจาก Robot...",
                   command=lambda: self._pull_weights_from_robot(win, matches, entries)
                   ).pack(side="left")

        win.protocol("WM_DELETE_WINDOW", cancel)
        win.bind("<Return>", lambda e: submit())
        entry_widgets[0].focus_set()
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        vals = [v.get().strip() or "0" for v in entries]
        self.send_input(text=",".join(vals))

    @staticmethod
    def _weight_sources_note():
        return ("รวม Node Force ที่จุดต่อ + Uniform Area Load บน Slab (panel) — "
                "ยังไม่รวม bar load แบบกระจาย (เช่น น้ำหนักผนังบนคาน)")

    def _ask_dl_ll_selection(self, parent, dl_cases, ll_cases):
        """Sub-dialog: pick one or more Dead-Load cases (+ optionally one or
        more Live-Load cases and a % to include). Returns
        (dl_nums: list[int], ll_nums: list[int], pct) or None if cancelled.
        Shared by the standalone weights panel's pull button and the
        seismic mega-panel's pull button."""
        sub = tk.Toplevel(parent)
        sub.title("ดึงน้ำหนักจาก Load Case ใน Robot")
        sub.transient(parent)
        sub.resizable(False, False)

        frm = ttk.Frame(sub, padding=16)
        frm.pack()
        ttk.Label(frm, text=self._weight_sources_note(), wraplength=440,
                  foreground="#b45309").grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        def make_multiselect(col, r, title, items):
            ttk.Label(frm, text=title).grid(row=r, column=col, sticky="w")
            list_frame = ttk.Frame(frm)
            list_frame.grid(row=r + 1, column=col, sticky="nsew", padx=(0, 12 if col == 0 else 0))
            lb = tk.Listbox(list_frame, selectmode="extended", font=("Consolas", 9),
                             height=min(len(items), 6), width=28, exportselection=False)
            lb.pack(side="left", fill="both", expand=True)
            sb = ttk.Scrollbar(list_frame, command=lb.yview)
            sb.pack(side="right", fill="y")
            lb["yscrollcommand"] = sb.set
            for n, nm in items:
                lb.insert("end", f"{n} - {nm}")
            return lb

        dl_lb = make_multiselect(0, 1, "Dead Load cases (เลือกได้หลายรายการ):", dl_cases)
        dl_lb.selection_set(0)  # default: first DL case picked

        ll_lb = make_multiselect(1, 1, "Live Load cases (เลือกได้หลายรายการ, ไม่บังคับ):", ll_cases)

        ttk.Label(frm, text="% Live Load ที่รวม (หัวข้อ 2.8.2):").grid(row=3, column=0, sticky="w", pady=(10, 0))
        pct_var = tk.StringVar(value="25")
        ttk.Entry(frm, textvariable=pct_var, width=10).grid(row=3, column=1, sticky="w", pady=(10, 0))

        sub_result = {"ok": False}

        def sub_ok():
            sub_result["ok"] = True
            sub_result["dl_nums"] = [dl_cases[i][0] for i in dl_lb.curselection()]
            sub_result["ll_nums"] = [ll_cases[i][0] for i in ll_lb.curselection()]
            try:
                sub_result["pct"] = float(pct_var.get()) / 100.0
            except ValueError:
                sub_result["pct"] = 0.0
            sub.destroy()

        def sub_cancel():
            sub.destroy()

        btns2 = ttk.Frame(sub, padding=16)
        btns2.pack(fill="x")
        ttk.Button(btns2, text="ยกเลิก", command=sub_cancel).pack(side="right")
        ttk.Button(btns2, text="ดึงข้อมูล", style="Accent.TButton", command=sub_ok).pack(side="right", padx=6)

        sub.protocol("WM_DELETE_WINDOW", sub_cancel)
        fit_popup(sub)
        sub.grab_set()
        sub.wait_window()

        if not sub_result["ok"]:
            return None
        if not sub_result["dl_nums"]:
            messagebox.showinfo("ไม่ได้เลือก Dead Load", "กรุณาเลือก Dead Load case อย่างน้อย 1 รายการ", parent=parent)
            return None
        return sub_result["dl_nums"], sub_result["ll_nums"], sub_result["pct"]

    @staticmethod
    def _sum_weights_for_levels(robot, seismic_mod, win32com_client, dl_nums, ll_nums, pct, story_levels):
        """|FZ| node-force + area(panel) x |PZ| uniform-load sums, summed
        across every case in dl_nums, blended with pct x the same summed
        across every case in ll_nums (if any given). Returns a list of kN
        totals matching story_levels' order."""
        node_force_t = win32com_client.constants.I_LRT_NODE_FORCE
        fz_t = win32com_client.constants.I_NFRV_FZ
        uniform_t = win32com_client.constants.I_LRT_UNIFORM
        pz_t = win32com_client.constants.I_URV_PZ

        def sums_for_case(case_num):
            node = seismic_mod.sum_node_fz_by_level(robot, case_num, story_levels, node_force_t, fz_t)
            panel = seismic_mod.sum_panel_uniform_loads_by_level(
                robot, case_num, story_levels, uniform_t, pz_t)
            return [n + p for n, p in zip(node, panel)]

        def sums_for_cases(case_nums):
            n = len(story_levels)
            totals = [0.0] * n
            for case_num in case_nums:
                for i, v in enumerate(sums_for_case(case_num)):
                    totals[i] += v
            return totals

        dl_sums = sums_for_cases(dl_nums)
        totals = list(dl_sums)
        if ll_nums:
            ll_sums = sums_for_cases(ll_nums)
            totals = [d + pct * l for d, l in zip(dl_sums, ll_sums)]
        return totals

    def _match_fresh_levels(self, seismic_mod, robot, matches, parent):
        """จับคู่แถวที่ Panel แสดงอยู่ (จาก console, ผ่าน STORY_ROW_RE matches)
        กับระดับที่ตรวจจับสดตอนนี้จากโมเดล ด้วยค่า Z (กันกรณีโมเดลถูกแก้ไขหลัง
        scan ครั้งแรก) คืน list ของ level dict ตามลำดับเดียวกับ matches หรือ
        None ถ้าจับคู่ไม่ได้ (แจ้ง error ให้ผู้ใช้แล้ว)"""
        try:
            fresh_levels = seismic_mod.detect_story_levels_raw(robot)
        except Exception as e:
            messagebox.showerror("อ่านโมเดลไม่สำเร็จ", str(e), parent=parent)
            return None
        story_levels = []
        for m in matches:
            target_z = float(m.group(2))
            best = min(fresh_levels, key=lambda lv: abs(lv["z"] - target_z))
            if abs(best["z"] - target_z) > 0.05:
                messagebox.showerror(
                    "ระดับไม่ตรงกัน",
                    f"หาโมเดลระดับ Z={target_z:.3f} ไม่เจอ (โมเดลอาจถูกแก้ไขหลัง scan ครั้งแรก) "
                    "กรุณากรอกน้ำหนักเองแทน", parent=parent)
                return None
            story_levels.append(best)
        return story_levels

    def _pull_weights_from_robot(self, parent_win, matches, entries):
        """'ดึงจาก Robot' (แผงน้ำหนักเดี่ยว) — sums (a) existing node-force
        loads and (b) uniform area loads on Slab objects (Panels: area x
        |PZ|, both read straight from Robot so no FE tributary-area math is
        reimplemented here) from a chosen Dead-Load case (+ optional % of a
        Live-Load case), grouped by story, and fills the weight fields for
        the user to review/edit. Still does NOT pick up distributed BAR
        loads (e.g. walls modelled as line loads on beams/columns) --
        splitting those between two end nodes correctly needs the same FE
        lumping Robot does internally, which is not safe to reimplement
        blind. See docstrings on auto_seismic_mayp.sum_node_fz_by_level /
        sum_panel_uniform_loads_by_level."""
        try:
            import win32com.client
            import auto_seismic_mayp as seismic_mod
        except Exception as e:
            messagebox.showerror("ผิดพลาด", f"โหลดโมดูลไม่สำเร็จ:\n{e}", parent=parent_win)
            return

        try:
            robot = _ensure_dispatch_robot()
            _ = robot.Project.Structure
        except Exception as e:
            messagebox.showerror("ต่อ Robot ไม่ได้", f"กรุณาเปิด Robot Structural Analysis ก่อน\n({e})",
                                  parent=parent_win)
            return

        story_levels = self._match_fresh_levels(seismic_mod, robot, matches, parent_win)
        if story_levels is None:
            return

        dl_cases = seismic_mod.list_simple_cases_by_nature(
            robot, win32com.client.constants.I_CN_PERMANENT)
        ll_cases = seismic_mod.list_simple_cases_by_nature(
            robot, win32com.client.constants.I_CN_EXPLOATATION)
        if not dl_cases:
            messagebox.showinfo("ไม่พบเคส Dead Load",
                                 "ไม่พบ Load Case ที่มี Nature = Dead ในโมเดล — กรุณากรอกน้ำหนักเอง",
                                 parent=parent_win)
            return

        selection = self._ask_dl_ll_selection(parent_win, dl_cases, ll_cases)
        if selection is None:
            return
        dl_nums, ll_nums, pct = selection

        try:
            totals = self._sum_weights_for_levels(
                robot, seismic_mod, win32com.client, dl_nums, ll_nums, pct, story_levels)
        except Exception as e:
            messagebox.showerror("ดึงข้อมูลไม่สำเร็จ", str(e), parent=parent_win)
            return

        for var, val in zip(entries, totals):
            var.set(f"{val:.2f}")
        messagebox.showinfo(
            "ดึงข้อมูลแล้ว",
            "กรอกค่าจาก Node Force + Uniform Area Load บน Slab ในโมเดลให้แล้ว — "
            "ตรวจสอบ/แก้ไขค่าก่อนกด \"ตกลง\"\n"
            "(หมายเหตุ: ยังไม่รวม bar load แบบกระจาย เช่น น้ำหนักผนังบนคาน "
            "ต้องบวกเพิ่มเองถ้ามี)", parent=parent_win)

    def _handle_site_select(self, line):
        """auto_seismic_mayp.py asks for the site location as one combined
        'NW|province|amphoe' or 'BKK|zone' line. Show a proper panel: a
        mode choice plus cascading province -> amphoe dropdowns (or a zone
        dropdown), reading the same lookup table the script itself uses."""
        try:
            import mayp1301_data
            db = mayp1301_data.load_ss_s1_table()
        except Exception:
            self._generic_text_popup(line)
            return
        provinces = sorted(db.keys())

        win = tk.Toplevel(self.root)
        win.title("เลือกที่ตั้งไซต์ (มยผ.1301/1302-61)")
        win.transient(self.root)
        win.resizable(False, False)

        frm = ttk.Frame(popup_body(win), padding=16)
        frm.pack()

        mode_var = tk.StringVar(value="NW")
        ttk.Label(frm, text="เลือกที่ตั้งไซต์", font=("Segoe UI", 10, "bold")).grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        def sync_state():
            nw = mode_var.get() == "NW"
            prov_combo.configure(state="readonly" if nw else "disabled")
            amp_combo.configure(state="readonly" if nw else "disabled")
            zone_combo.configure(state="disabled" if nw else "readonly")

        ttk.Radiobutton(frm, text="ทั่วประเทศ (เลือกจังหวัด/อำเภอ)", variable=mode_var,
                        value="NW", command=sync_state).grid(row=1, column=0, columnspan=2, sticky="w")
        ttk.Radiobutton(frm, text="แอ่งกรุงเทพฯ (ระบุโซน 1-10 จากรูปที่ 1.4-5)", variable=mode_var,
                        value="BKK", command=sync_state).grid(row=2, column=0, columnspan=2, sticky="w", pady=(0, 8))

        ttk.Label(frm, text="จังหวัด:").grid(row=3, column=0, sticky="w")
        prov_var = tk.StringVar()
        prov_combo = ttk.Combobox(frm, textvariable=prov_var, values=provinces,
                                   state="readonly", width=30)
        prov_combo.grid(row=3, column=1, sticky="w", pady=2)

        ttk.Label(frm, text="อำเภอ:").grid(row=4, column=0, sticky="w")
        amp_var = tk.StringVar()
        amp_combo = ttk.Combobox(frm, textvariable=amp_var, values=[], state="readonly", width=30)
        amp_combo.grid(row=4, column=1, sticky="w", pady=2)

        ttk.Label(frm, text="โซนแอ่งกรุงเทพฯ:").grid(row=5, column=0, sticky="w")
        zone_var = tk.StringVar()
        zone_combo = ttk.Combobox(frm, textvariable=zone_var,
                                   values=[str(i) for i in range(1, 11)],
                                   state="readonly", width=30)
        zone_combo.grid(row=5, column=1, sticky="w", pady=2)

        def on_province_change(*_):
            amps = sorted(db.get(prov_var.get(), {}).keys())
            amp_combo["values"] = amps
            amp_var.set(amps[0] if amps else "")
        prov_combo.bind("<<ComboboxSelected>>", on_province_change)
        if provinces:
            prov_combo.current(0)
            on_province_change()
        zone_combo.current(0)
        sync_state()

        result = {"ok": False}

        def submit():
            result["ok"] = True
            win.destroy()

        def cancel():
            result["ok"] = False
            win.destroy()

        btns = ttk.Frame(win, padding=16)
        btns.pack(fill="x")
        ttk.Button(btns, text="ยกเลิก", command=cancel).pack(side="right")
        ttk.Button(btns, text="ตกลง", style="Accent.TButton", command=submit).pack(side="right", padx=6)
        win.protocol("WM_DELETE_WINDOW", cancel)
        fit_popup(win)
        win.grab_set()
        win.wait_window()

        if not result["ok"]:
            self.out_queue.put("\nยกเลิก — หยุดการทำงาน\n")
            self.stop_tool()
            return

        if mode_var.get() == "NW":
            answer = f"NW|{prov_var.get()}|{amp_var.get()}"
        else:
            answer = f"BKK|{zone_var.get()}"
        self.send_input(text=answer)

    def _generic_text_popup(self, prompt):
        val = simpledialog.askstring("ต้องการข้อมูล", prompt, parent=self.root)
        self.send_input(text="" if val is None else val)

    def _extract_items(self, item_re):
        """Scan already-printed console lines backward for a list block that
        ends right before the current prompt, matching item_re per line."""
        items = []
        collecting = False
        for line in reversed(self._console_lines):
            m = item_re.match(line.strip())
            if m:
                collecting = True
                items.append(m)
            elif collecting:
                break
        items.reverse()
        return items

    def clear_console(self):
        self.console.configure(state="normal")
        self.console.delete("1.0", "end")
        self.console.configure(state="disabled")

    # -- running tools ---------------------------------------------------

    def _repair_com_cache(self):
        """ซ่อม cache win32com (gen_py) ที่เสียก่อนเริ่มทุกเครื่องมือ -- ต้องทำก่อนที่สคริปต์
        จะ import cache เป็นครั้งแรก ไม่งั้นซ่อมกลางทางในโปรเซสเดิมไม่ได้ผล (ดู gencache_repair.py)
        ถ้าไม่มีไฟล์/ซ่อมไม่ได้ก็ข้ามไป ไม่ขวางการรันเครื่องมือ"""
        helper = os.path.join(BASE_DIR, "gencache_repair.py")
        if not os.path.isfile(helper):
            return
        try:
            r = subprocess.run(
                ["python", helper], cwd=BASE_DIR, capture_output=True, text=True,
                encoding="utf-8", errors="replace", timeout=20,
                creationflags=CREATE_NO_WINDOW)
            msg = (r.stdout or "").strip()
            if msg:
                self.out_queue.put(f"\n[{msg}]\n")
        except Exception:
            pass

    def run_tool(self, label, script):
        if self.proc is not None:
            messagebox.showinfo("กำลังทำงาน", "มีงานกำลังรันอยู่ กรุณารอหรือกด Stop ก่อน")
            return

        script_path = os.path.join(BASE_DIR, script)
        self._repair_com_cache()
        try:
            proc = subprocess.Popen(
                ["python", "-u", script_path],
                cwd=BASE_DIR,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                creationflags=CREATE_NEW_PROCESS_GROUP | CREATE_NO_WINDOW,
            )
        except Exception as e:
            messagebox.showerror("เปิดไม่ได้", f"รัน '{label}' ไม่สำเร็จ:\n{type(e).__name__}: {e}")
            return

        self.proc = proc
        self.proc_label = label
        self._current_line = ""
        self._console_lines = []
        self._idle_ticks = 0
        self._prompt_open = False
        self._staged_answers = {}
        self._staged_float_value = None
        self._last_line = ""
        self._saw_error = False
        self._set_status("run", f"กำลังรัน: {label}")
        for b, _script in self.tool_buttons:
            b.state(["disabled"])
        self.stop_btn.state(["!disabled"])
        self.progress.start()
        self.input_frame.pack(fill="x", pady=(6, 0))
        self._set_console_visible(True)

        self.out_queue.put(f"\n{'=' * 56}\n▶ เริ่ม: {label}  ({os.path.basename(script)})\n{'=' * 56}\n")
        threading.Thread(target=self._reader, args=(proc,), daemon=True).start()

    def _reader(self, proc):
        try:
            while True:
                ch = proc.stdout.read(1)
                if ch == "":
                    break
                self.out_queue.put(ch)
        except Exception:
            pass
        finally:
            code = proc.wait()
            label = self.proc_label
            stopped = getattr(proc, "_stopped_by_user", False)
            if code == 0:
                self.out_queue.put(f"\n✔ เสร็จสิ้น: {label}\n")
            elif stopped:
                self.out_queue.put(f"\n■ หยุดการทำงานแล้ว: {label}\n")
            else:
                self.out_queue.put(f"\n✘ {label} จบด้วย exit code {code}\n")
            self.root.after(0, lambda: self._task_done(code, stopped, label))

    def send_input(self, text=None):
        if self.proc is None or self.proc.stdin is None:
            return
        if text is None:
            text = self.input_var.get()
            self.input_var.set("")
        try:
            self.proc.stdin.write(text + "\n")
            self.proc.stdin.flush()
        except Exception:
            pass
        self.out_queue.put(text + "\n")

    def stop_tool(self):
        if self.proc is None:
            return
        proc = self.proc
        proc._stopped_by_user = True
        self.out_queue.put(f"\n■ กำลังหยุด: {self.proc_label} ...\n")
        try:
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                capture_output=True, timeout=10,
            )
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass

    def _task_done(self, code=0, stopped=False, label=None):
        # _poll_queue วนทุก 80ms -- เอาต์พุตท้ายๆ อาจยังค้างในคิว (เช่น "ERROR: ..." แล้ว exit 0)
        # ต้องอ่านให้หมดก่อน ไม่งั้น _saw_error จะยังไม่ถูกตั้งตอนตัดสินสถานะด้านล่าง
        self._drain_queue()
        self.proc = None
        self.proc_label = None
        self.progress.stop()
        if code == 0 and self._saw_error:
            # สคริปต์หลายตัวพิมพ์ "ERROR: ..." แล้ว sys.exit() ด้วย code 0 -- อย่าบอกว่าสำเร็จ
            self._set_status("err", f"{label}: พบข้อความ ERROR ในผลลัพธ์ — ดูใน Console")
            self._set_console_visible(True)
        elif code == 0:
            self._set_status("ok", f"เสร็จสิ้น: {label}")
        elif stopped:
            self._set_status("stop", f"หยุดการทำงานแล้ว: {label}")
        else:
            self._set_status("err", f"{label} จบด้วย exit code {code} — ดูรายละเอียดใน Console")
            self._set_console_visible(True)
        for b, script in self.tool_buttons:
            if os.path.isfile(os.path.join(BASE_DIR, script)):
                b.state(["!disabled"])
        self.stop_btn.state(["disabled"])
        self.input_frame.pack_forget()

    def on_close(self):
        if self.proc is not None:
            if not messagebox.askyesno("ยืนยันปิด", "มีงานกำลังรันอยู่ ต้องการหยุดแล้วปิดโปรแกรมหรือไม่?"):
                return
            self.stop_tool()
        self.root.destroy()


def main():
    root = tk.Tk()
    try:
        _apply_theme(root)
    except Exception:
        pass
    app = App(root)
    root.protocol("WM_DELETE_WINDOW", app.on_close)
    root.mainloop()


if __name__ == "__main__":
    main()
