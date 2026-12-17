# -*- coding: utf-8 -*-
"""AUTO SEISMIC (มยผ.1301/1302-61) — สร้างแรงแผ่นดินไหวสถิตเทียบเท่า (บทที่ 3)
ลงในโมเดล Robot Structural Analysis ที่เปิดอยู่

ขั้นตอน
-------
1. อ่านพิกัด Z ของ node ทั้งหมดในโมเดล -> จัดกลุ่มเป็น "ชั้น" อัตโนมัติ ให้ผู้ใช้ตรวจทาน
2. ถามน้ำหนักประสิทธิผล (Effective Seismic Weight, หัวข้อ 2.8.2) ของแต่ละชั้น
3. เลือกจังหวัด/อำเภอ (หรือโซนแอ่งกรุงเทพฯ) -> ได้ Ss, S1 (หรือ Sa โดยตรงถ้าอยู่ในแอ่งกรุงเทพฯ)
4. เลือกประเภทชั้นดิน, ประเภทความสำคัญอาคาร, ระบบโครงสร้าง (R, Omega0, Cd)
5. คำนวณ T, Sa, Cs, V, Fx ตามบทที่ 3
6. สร้าง Load Case ใหม่ 2 เคส (EQx, EQy) Nature = Seismic แล้วใส่ Fx เป็นแรงจุดที่ node
   ทุกตัวของแต่ละชั้น (แบ่งเท่า ๆ กัน — ใช้ได้เมื่อชั้นนั้นมี Rigid Diaphragm)

ข้อควรระวัง
-----------
- สคริปต์นี้เขียนตาม RobotOM API มาตรฐาน (win32com gencache) แต่ยังไม่เคยรันทดสอบกับ
  Robot จริง (พัฒนานอก session ที่มี Robot ติดตั้งอยู่) — รันครั้งแรกควรตรวจสอบผลลัพธ์ที่ได้
  (ค่า Fx ที่ print และ Node Force ที่ถูกสร้างใน Robot) เทียบกับที่คำนวณเองก่อนใช้งานจริง
- การกระจาย Fx เท่า ๆ กันในแต่ละ node ของชั้น ถือว่าไดอะแฟรมเป็น Rigid — ถ้าเป็น Semi-Rigid/
  Flexible diaphragm ต้องแก้วิธีกระจายแรงเอง (หัวข้อ 3.5)
- Ss/S1 รายอำเภอผ่านการ parse จาก OCR ของ PDF ทางการ ควรสุ่มตรวจกับต้นฉบับก่อนใช้งานจริง
"""
import sys
import math
import unicodedata

import win32com.client
import win32com.client.dynamic

import mayp1301_calc as calc
from mayp1301_data import (
    load_ss_s1_table, SITE_CLASSES, SITE_CLASS_LABELS, IMPORTANCE_FACTOR,
    OCCUPANCY_LABELS, STRUCTURAL_SYSTEMS,
)

try:
    sys.stdout.reconfigure(encoding="utf-8")
    # ROBOT_LAUNCHER.py's subprocess.Popen(..., encoding="utf-8") writes
    # answers to this process's stdin as UTF-8 bytes -- but that only fixes
    # the PARENT side. This child's own sys.stdin still defaults to the
    # Windows console codepage (e.g. cp874 on a Thai locale) when not
    # reconfigured, so input() silently mis-decodes any Thai text sent back
    # through a Panel (province/amphoe names) into garbage/surrogate
    # characters. Must reconfigure stdin here too, not just stdout.
    sys.stdin.reconfigure(encoding="utf-8")
except Exception:
    pass


# ---------------------------------------------------------------------------
# Robot connection helpers
# ---------------------------------------------------------------------------

def connect_robot():
    try:
        import gencache_repair
        # EnsureDispatch + กู้ gen_py cache ที่เสียได้ในโปรเซสเดิม
        robot = gencache_repair.ensure_dispatch("Robot.Application")
        _ = robot.Project.Structure  # forces a real round-trip
        return robot
    except Exception as e:
        print("ERROR: กรุณาเปิดโปรแกรม Robot Structural Analysis และเปิดโมเดลก่อน")
        print(f"       ({e})")
        sys.exit(1)


def resolve_constant(*names):
    """ลองหาชื่อ constant ที่ถูกต้องจาก win32com.client.constants (สร้างจาก
    RobotOM type library ที่ gencache.EnsureDispatch โหลดไว้) — กันกรณีชื่อ
    enum สะกดต่างกันเล็กน้อยระหว่างเวอร์ชัน Robot"""
    tried = []
    for name in names:
        tried.append(name)
        try:
            return getattr(win32com.client.constants, name)
        except AttributeError:
            continue
    print(f"ERROR: หา RobotOM constant ไม่เจอ (ลองแล้ว: {', '.join(tried)})")
    print("       เปิด Python แล้วรัน:")
    print("         import win32com.client")
    print('         win32com.client.gencache.EnsureDispatch("Robot.Application")')
    print("         print([c for c in dir(win32com.client.constants) if 'SEISMIC' in c.upper()])")
    print("       แล้วแก้ชื่อ constant ในสคริปต์นี้ให้ตรงกับที่เจอ")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Story detection
# ---------------------------------------------------------------------------

NO_NODES_MESSAGE = (
    "โมเดลไม่มี node ใด ๆ (หรือยังไม่ได้ Generate Calculation Model — "
    "ถ้าเป็นโปรเจกต์แบบ Building/Storeys ต้องมี node/bar ก่อน ลองสั่ง Calculations "
    "หรือวาดโครงสร้างให้ครบก่อนรันเครื่องมือนี้)"
)


def detect_story_levels_raw(robot, z_tol=0.05):
    """อ่าน Z ของทุก node -> จัดกลุ่มเป็นระดับชั้น เรียงจากต่ำสุด(ฐาน)ไปสูงสุด(หลังคา)
    คืน list ของ dict: {"z": float, "nodes": [node_number,...]}
    Raise RuntimeError (ไม่ sys.exit) เพื่อให้เรียกใช้จากโปรเซส GUI (ROBOT_LAUNCHER.py)
    ได้โดยตรงโดยไม่ทำให้ทั้งโปรแกรมปิดถ้าโมเดลว่าง"""
    # Nodes.GetAll() คืน IRobotCollection ที่ .Get(i) ให้ตัว node object โดยตรง
    # (index ต่อเนื่อง 1..Count ไม่ใช่หมายเลข node) — รูปแบบเดียวกับ Cases.GetAll()
    # ที่ยืนยันแล้วว่าใช้งานได้จริงใน autoloadcombination.py/delete_combinations.py
    node_col = robot.Project.Structure.Nodes.GetAll()
    n = node_col.Count
    if n == 0:
        raise RuntimeError(NO_NODES_MESSAGE)

    buckets = {}
    for i in range(1, n + 1):
        node = node_col.Get(i)
        z = round(node.Z, 3)
        buckets.setdefault(z, []).append(node.Number)

    zs = sorted(buckets.keys())
    merged = []
    for z in zs:
        if merged and abs(z - merged[-1]["z"]) <= z_tol:
            merged[-1]["nodes"].extend(buckets[z])
        else:
            merged.append({"z": z, "nodes": list(buckets[z])})
    return merged


def detect_story_levels(robot, z_tol=0.05):
    """Console-script wrapper: same as detect_story_levels_raw() but prints
    the error and exits the process on failure (used by main() below)."""
    try:
        return detect_story_levels_raw(robot, z_tol=z_tol)
    except RuntimeError as e:
        print(f"ERROR: {e}")
        sys.exit(1)


# Prompt/marker text matched *verbatim* (or by suffix) by ROBOT_LAUNCHER.py
# to trigger a proper GUI Panel instead of the plain "พิมพ์ตอบ" text box.
# Keep these in sync with ROBOT_LAUNCHER.py if you change them.
LEVEL_EXCLUDE_PROMPT = "เลือกระดับที่จะตัดออก (ไม่ใช่ชั้นอาคาร เช่น ฐานราก, จุดพิเศษ):"
CHOICE_PROMPT_SUFFIX = " — เลือกจากลิสต์:"


def review_story_levels(levels):
    base_z = levels[0]["z"]
    print("-" * 60)
    print(f"ตรวจพบ {len(levels)} ระดับ (Z) จาก node ในโมเดล — ระดับต่ำสุด Z={base_z:.3f} ถือเป็นฐาน (ตัดออกเป็นค่าเริ่มต้น)")
    # Machine-readable row list -- ROBOT_LAUNCHER.py scans these to build a
    # multi-select Panel (เลือกระดับที่จะตัดออกเพิ่มจากฐาน)
    for idx, lv in enumerate(levels):
        print(f"#{idx} Z={lv['z']:.3f} h={lv['z']-base_z:.3f} nodes={len(lv['nodes'])}")
    ans = input(LEVEL_EXCLUDE_PROMPT).strip()
    exclude = {0}
    if ans and ans != "q":
        for part in ans.split(","):
            part = part.strip()
            if part.isdigit():
                exclude.add(int(part))
    story_levels = [lv for idx, lv in enumerate(levels) if idx not in exclude]
    if not story_levels:
        print("ERROR: ไม่เหลือชั้นอาคารให้คำนวณ")
        sys.exit(1)
    return base_z, story_levels


# ---------------------------------------------------------------------------
# Interactive input helpers
# ---------------------------------------------------------------------------

def ask_float(prompt, default=None):
    """prompt แบบมี default -> ต่อท้ายด้วยรูปแบบคงที่ [ค่าเริ่มต้น=X]: ให้ ROBOT_LAUNCHER.py
    จับคู่ด้วย regex (ดู FLOAT_PROMPT_RE) แล้วเปิด Panel กรอกตัวเลขที่ prefill ค่า default
    ไว้ให้แทนกล่องพิมพ์ตอบเปล่า ๆ — ใช้ regex ปลายบรรทัด (จบด้วย ':' แน่นอน) แทนการเทียบ
    suffix ตรง ๆ เพื่อไม่ให้พังจากช่องว่างท้ายบรรทัดที่ .strip() ตัดออกไปก่อนเทียบ
    (บั๊กเดียวกับที่เจอใน CHOICE_PROMPT_SUFFIX มาก่อน)"""
    full_prompt = prompt.rstrip()
    if default is not None:
        full_prompt = f"{full_prompt.rstrip(':').rstrip()} [ค่าเริ่มต้น={default:g}]:"
    while True:
        raw = input(full_prompt + " ").strip()
        if not raw and default is not None:
            return default
        try:
            return float(raw)
        except ValueError:
            print("  กรุณาใส่ตัวเลข")


def choose_from_list(prompt, options):
    """options: list of str -> คืน index ที่เลือก
    ต่อท้าย prompt ด้วย CHOICE_PROMPT_SUFXFIX คงที่เสมอ เพื่อให้ ROBOT_LAUNCHER.py
    จับคู่แบบ generic แล้วเปิด Panel เลือกรายการแทนกล่องพิมพ์ตอบ — ใช้ได้กับทุกจุด
    ที่เรียก choose_from_list โดยไม่ต้องเพิ่ม handler ใหม่ทีละจุด"""
    for i, opt in enumerate(options, 1):
        print(f"  [{i}] {opt}")
    # NOTE: ROBOT_LAUNCHER.py compares against self._current_line.strip(),
    # so CHOICE_PROMPT_SUFFIX itself must NOT end in whitespace or the
    # endswith() match there will never fire. Any trailing space added here
    # for CLI display is fine since it gets stripped before matching.
    full_prompt = prompt.rstrip().rstrip(":").rstrip() + CHOICE_PROMPT_SUFFIX + " "
    while True:
        raw = input(full_prompt).strip()
        if raw.isdigit() and 1 <= int(raw) <= len(options):
            return int(raw) - 1
        print("  กรุณาเลือกหมายเลขในลิสต์")


# Prompt text is matched *verbatim* by ROBOT_LAUNCHER.py to trigger a proper
# GUI Panel (multi-field form / cascading dropdowns) instead of the plain
# "พิมพ์ตอบ" text box. Keep these two strings in sync with ROBOT_LAUNCHER.py
# if you ever change them. The plain-text protocol below is also usable by
# hand when running this script standalone (outside the Suite).
STORY_WEIGHTS_PROMPT = "กรอกน้ำหนักทุกชั้น (คั่นด้วยจุลภาค, kN):"
SITE_SELECT_PROMPT = "เลือกที่ตั้งไซต์ (พิมพ์ NW|จังหวัด|อำเภอ หรือ BKK|โซน):"


def get_story_weights(base_z, story_levels):
    print("-" * 60)
    print("น้ำหนักประสิทธิผลของแต่ละชั้น (Effective Seismic Weight, kN)")
    print("(น้ำหนักตายตัว + เปอร์เซ็นต์น้ำหนักบรรทุกจรตามหัวข้อ 2.5 ของ มยผ.1301/1302-61)")
    # Machine-readable row list -- ROBOT_LAUNCHER.py scans these to build the
    # weight-entry Panel (one field per floor, submitted all at once).
    for idx, lv in enumerate(story_levels, 1):
        print(f"#{idx} Z={lv['z']:.3f} h={lv['z']-base_z:.3f} nodes={len(lv['nodes'])}")
    n = len(story_levels)
    while True:
        raw = input(STORY_WEIGHTS_PROMPT).strip()
        parts = [p.strip() for p in raw.split(",")]
        if len(parts) != n:
            print(f"  ต้องใส่ {n} ค่า คั่นด้วยจุลภาค (ได้ {len(parts)} ค่า) ลองใหม่")
            continue
        try:
            weights = [float(p) if p else 0.0 for p in parts]
        except ValueError:
            print("  มีค่าที่ไม่ใช่ตัวเลข ลองใหม่")
            continue
        if any(w < 0 for w in weights):
            print("  น้ำหนักต้องไม่ติดลบ ลองใหม่")
            continue
        if sum(weights) <= 0:
            print("  น้ำหนักทุกชั้นเป็น 0 หมด (เว้นว่างไว้ทั้งหมดหรือเปล่า?) ต้องใส่น้ำหนักจริง "
                  "อย่างน้อยชั้นใดชั้นหนึ่งก่อนไปต่อ — ลองใหม่ หรือกดปุ่ม \"ดึงจาก Robot\"")
            continue
        return weights


# ---------------------------------------------------------------------------
# Site data selection
# ---------------------------------------------------------------------------

def select_site_ss_s1():
    db = load_ss_s1_table()
    print("-" * 60)
    print("เลือกที่ตั้งไซต์: NW = ทั่วประเทศ (จังหวัด/อำเภอ), BKK = แอ่งกรุงเทพฯ (โซน 1-10 จากรูปที่ 1.4-5)")
    while True:
        raw = input(SITE_SELECT_PROMPT).strip()
        parts = raw.split("|")
        mode = parts[0].strip().upper() if parts else ""
        if mode == "NW" and len(parts) == 3:
            # normalize to NFC to match load_ss_s1_table()'s keys -- see the
            # docstring there for why a byte-identical match can't be assumed
            province = unicodedata.normalize("NFC", parts[1].strip())
            amphoe = unicodedata.normalize("NFC", parts[2].strip())
            rec = db.get(province, {}).get(amphoe)
            if rec is None:
                amp_list = db.get(province)
                if amp_list is None:
                    print(f"  ไม่พบจังหวัด '{province}' ในฐานข้อมูล (ตรวจสอบว่าไม่ใช่ 1 ใน 6 จังหวัด "
                          "แอ่งกรุงเทพฯ ที่ต้องเลือกโหมด BKK แทน) ลองใหม่")
                else:
                    print(f"  พบจังหวัด '{province}' แต่ไม่พบอำเภอ '{amphoe}' — "
                          f"อำเภอที่มีในฐานข้อมูล: {', '.join(sorted(amp_list.keys())[:8])}"
                          f"{' ...' if len(amp_list) > 8 else ''} ลองใหม่")
                continue
            print(f"  -> Ss={rec['Ss']}, S1={rec['S1']} ({province}/{amphoe})")
            return {"mode": "nationwide", "Ss": rec["Ss"], "S1": rec["S1"],
                    "label": f"{province}/{amphoe}"}
        if mode == "BKK" and len(parts) == 2:
            try:
                zone = int(parts[1].strip())
            except ValueError:
                zone = -1
            if zone in range(1, 11):
                return {"mode": "bangkok", "zone": zone, "label": f"แอ่งกรุงเทพฯ โซน {zone}"}
            print("  โซนต้องเป็นตัวเลข 1-10 ลองใหม่")
            continue
        print("  รูปแบบไม่ถูกต้อง พิมพ์ NW|จังหวัด|อำเภอ หรือ BKK|โซน")


# ---------------------------------------------------------------------------
# Optional: pull story weights from existing loads in the model ("ดึงจาก
# Robot" button in the Story Weights panel). Sums (a) the applied |FZ|
# node-force records and (b) uniform area loads on Slab objects (Panels),
# of a chosen Dead-Load case (+ a % of a chosen Live-Load case), grouped by
# story. Distributed BAR loads (walls modelled on beams/columns) are still
# NOT picked up -- see the docstrings below for why panel loads are safe to
# include (closed-form area x pressure, no FE lumping needed) while bar
# tributary splitting is not. Always shown to the user as editable fields
# before use, never auto-submitted.
#
# UNITS: RobotOM always returns/accepts raw values in base SI units (N, m,
# Pa) regardless of the project's configured DISPLAY unit (confirmed live:
# Preferences.Units force display was "kgf" with GetCoeff==9.80665 == g,
# while the raw record value was in the thousands for an ordinary slab dead
# load -- consistent with Pa, not kgf/m^2). Every function here that reads
# or writes a Robot load value converts N <-> kN explicitly; don't add a
# new one without doing the same.
# ---------------------------------------------------------------------------

N_PER_KN = 1000.0


def list_simple_cases_by_nature(robot, nature_const):
    """คืน list ของ (case_number, case_name) สำหรับ Simple Case ที่มี Nature
    ตรงกับที่ระบุ (เช่น Dead=0, Live=1 ตาม IRobotCaseNature)"""
    cases = robot.Project.Structure.Cases
    case_col = cases.GetAll()
    result = []
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Type == 0 and rc.Nature == nature_const:  # Type 0 = Simple Case
            result.append((rc.Number, rc.Name))
    return result


def sum_node_fz_by_level(robot, case_number, story_levels, node_force_type_const, fz_dof_const):
    """รวมค่า |FZ| ของ node-force record ทั้งหมดในเคสที่ระบุ แยกตาม story_levels
    (ใช้เฉพาะโหลดที่ใส่ตรงที่ node เป็น Node Force เท่านั้น) คืน list (หน่วย kN)
    ความยาวเท่า story_levels เรียงลำดับเดียวกัน"""
    node_to_level = {}
    for idx, lv in enumerate(story_levels):
        for n in lv["nodes"]:
            node_to_level[n] = idx

    sums_n = [0.0] * len(story_levels)
    cases = robot.Project.Structure.Cases
    # dynamic.Dispatch resolves .Records via plain IDispatch, without
    # CastTo's gencache-based named-interface generation -- the operation
    # that could crash on a stale win32com gen_py cache.
    case_obj = win32com.client.dynamic.Dispatch(cases.Get(case_number))
    records = case_obj.Records
    for i in range(1, records.Count + 1):
        rec = records.Get(i)
        if rec.Type != node_force_type_const:
            continue
        fz = rec.GetValue(fz_dof_const)
        objs = rec.Objects
        for j in range(1, objs.Count + 1):
            node_num = objs.Get(j)
            level_idx = node_to_level.get(node_num)
            if level_idx is not None:
                sums_n[level_idx] += abs(fz)
    return [s / N_PER_KN for s in sums_n]


def detect_slab_levels(robot):
    """คืน list ของ (panel_number, area_m2, z) สำหรับทุก object ที่เป็น
    Slab (StructuralType == SLAB) ในโมเดล พื้นที่จาก Robot เอง (CalcArea,
    หน่วย m^2 เสมอไม่ว่าจะตั้งหน่วยแสดงผลเป็นอะไร) และ Z จากจุดมุมแรกของรูป
    (สมมติว่าเป็นแผ่นราบแนวนอน ซึ่งเป็นกรณีปกติของพื้น/หลังคา)"""
    objs = robot.Project.Structure.Objects
    col = objs.GetAll()
    slab_type = win32com.client.constants.I_OST_SLAB
    slabs = []
    for i in range(1, col.Count + 1):
        o = col.Get(i)
        if objs.GetStructuralType(o.Number) != slab_type:
            continue
        area = objs.CalcArea(o.Number)
        dp = o.Main.DefPoints
        if dp.Count == 0:
            continue
        z = dp.Get(1).Z
        slabs.append((o.Number, area, z))
    return slabs


def sum_panel_uniform_loads_by_level(robot, case_number, story_levels,
                                      uniform_type_const, pz_dof_const, z_tol=0.05):
    """รวมน้ำหนักจาก Uniform Area Load (I_LRT_UNIFORM) บน object ที่เป็น Slab
    แยกตามชั้น: total = |PZ (Pa)| x area (m^2) ต่อแผ่น แล้วรวมตามชั้นที่ตรง Z
    กับ slab นั้น (จับคู่ด้วย z ของแผ่น ไม่ใช่ node ของแผ่น เพราะ Main.Nodes
    ว่างเปล่าจนกว่าจะ mesh -- CalcArea และ DefPoints ใช้งานได้แม้ยังไม่ mesh)
    คืน list (หน่วย kN) ความยาวเท่า story_levels"""
    slabs = detect_slab_levels(robot)
    slab_to_level = {}
    for panel_num, area, z in slabs:
        for idx, lv in enumerate(story_levels):
            if abs(lv["z"] - z) <= z_tol:
                slab_to_level[panel_num] = (idx, area)
                break

    sums_n = [0.0] * len(story_levels)
    cases = robot.Project.Structure.Cases
    # dynamic.Dispatch resolves .Records via plain IDispatch, without
    # CastTo's gencache-based named-interface generation -- the operation
    # that could crash on a stale win32com gen_py cache.
    case_obj = win32com.client.dynamic.Dispatch(cases.Get(case_number))
    records = case_obj.Records
    for i in range(1, records.Count + 1):
        rec = records.Get(i)
        if rec.Type != uniform_type_const:
            continue
        pz = rec.GetValue(pz_dof_const)
        objs = rec.Objects
        for j in range(1, objs.Count + 1):
            panel_num = objs.Get(j)
            hit = slab_to_level.get(panel_num)
            if hit is not None:
                level_idx, area = hit
                sums_n[level_idx] += abs(pz) * area
    return [s / N_PER_KN for s in sums_n]


# ---------------------------------------------------------------------------
# Robot load-case creation
# ---------------------------------------------------------------------------

def next_case_number(cases):
    case_col = cases.GetAll()
    max_num = 0
    for i in range(1, case_col.Count + 1):
        rc = case_col.Get(i)
        if rc.Number > max_num:
            max_num = rc.Number
    return max_num + 1


def create_seismic_case(robot, cases, case_num, name, nature_const, static_type_const):
    cases.CreateSimple(case_num, name, nature_const, static_type_const)
    # A freshly created case comes back from cases.Get() typed as the base
    # IRobotCase interface (no .Records) until re-wrapped. dynamic.Dispatch()
    # resolves it via plain IDispatch, without CastTo's gencache-based named-
    # interface generation -- the operation that could crash on a stale
    # win32com gen_py cache.
    return win32com.client.dynamic.Dispatch(cases.Get(case_num))


def apply_story_forces(simple_case, story_levels, forces, dof_const, node_force_type_const):
    """forces: list เท่ากับจำนวนชั้น (Fx ต่อชั้น รวมทั้งชั้น, หน่วย kN) -> แบ่งเท่า ๆ กัน
    ในทุก node ของชั้นนั้น (สมมติ Rigid Diaphragm) แล้วแปลงเป็น N ก่อนใส่ลง Robot
    (ดู UNITS note เหนือ sum_node_fz_by_level — RobotOM รับ/คืนค่าแรงเป็น N เสมอ
    ไม่ว่าจะตั้งหน่วยแสดงผลของโปรเจกต์เป็นอะไร)

    ยืนยันแล้วด้วยการรันจริงกับ Robot 24.0 (live COM session):
    records.New(type) คืนค่า index (int) ไม่ใช่ตัว record — ต้อง records.Get(index)
    ถึงจะได้ IRobotLoadRecord มาตั้งค่า ไม่มีเมธอด records.Set()"""
    records = simple_case.Records
    for lv, f_total_kn in zip(story_levels, forces):
        node_list = lv["nodes"]
        if not node_list:
            continue
        f_each_n = (f_total_kn * N_PER_KN) / len(node_list)
        for node_num in node_list:
            idx = records.New(node_force_type_const)
            rec = records.Get(idx)
            rec.Objects.AddOne(node_num)
            rec.SetValue(dof_const, f_each_n)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def remember_site(robot, site, params):
    """Keep this model's S_DS for AUTO LOAD COMBO (ASCE 7-16) (Ev = 0.2 S_DS D)."""
    try:
        import seismic_memory
        model = robot.Project.FileName
        if params:
            ok = seismic_memory.save_site(model, sds=params["SDS"], sd1=params["SD1"])
            msg = f"บันทึก SDS={params['SDS']:.4f} ของโมเดลนี้ไว้ให้ AUTO LOAD COMBO (ASCE 7-16)"
        else:
            ok = seismic_memory.save_site(model, sds=None, zone=site.get("zone"))
            msg = "แอ่งกรุงเทพฯ ไม่มีค่า SDS — ช่อง SDS ใน ASCE 7-16 ต้องกรอกเอง"
        print(msg if ok else "หมายเหตุ: โมเดลยังไม่ได้ Save เป็นไฟล์ จึงจำค่า SDS ไว้ไม่ได้")
    except Exception as e:                       # remembering is a convenience only
        print(f"หมายเหตุ: บันทึกค่า SDS ไม่สำเร็จ ({e})")


def main():
    robot = connect_robot()

    print("=" * 60)
    print("AUTO SEISMIC (มยผ.1301/1302-61) — วิธีแรงสถิตเทียบเท่า (บทที่ 3)")
    print("=" * 60)

    levels = detect_story_levels(robot)
    base_z, story_levels = review_story_levels(levels)
    weights = get_story_weights(base_z, story_levels)
    w_total = sum(weights)
    heights = [lv["z"] - base_z for lv in story_levels]
    building_height = heights[-1]

    site = select_site_ss_s1()

    if site["mode"] == "nationwide":
        print("-" * 60)
        sc_idx = choose_from_list(
            "เลือกประเภทชั้นดิน: ",
            [SITE_CLASS_LABELS[s] for s in SITE_CLASSES],
        )
        site_class = SITE_CLASSES[sc_idx]
        params = calc.design_spectral_params(site["Ss"], site["S1"], site_class)
        print(f"  Fa={params['Fa']:.3f}  Fv={params['Fv']:.3f}  "
              f"SDS={params['SDS']:.4f}  SD1={params['SD1']:.4f}")

    print("-" * 60)
    occ_keys = ["I", "II", "III", "IV"]
    occ_idx = choose_from_list(
        "เลือกประเภทความสำคัญอาคาร (Occupancy Category): ",
        [OCCUPANCY_LABELS[k] for k in occ_keys],
    )
    occupancy = occ_keys[occ_idx]
    importance = IMPORTANCE_FACTOR[occupancy]

    print("-" * 60)
    sys_idx = choose_from_list(
        "เลือกระบบโครงสร้างต้านแรงด้านข้าง (ตารางที่ 2.3-1): ",
        [f"{label}  [R={r}, Omega0={o0}, Cd={cd}]"
         for label, r, o0, cd in STRUCTURAL_SYSTEMS],
    )
    sys_label, r_factor, omega0, cd = STRUCTURAL_SYSTEMS[sys_idx]

    print("-" * 60)
    mat_idx = choose_from_list(
        "วัสดุโครงสร้างหลัก (สำหรับสูตรประมาณคาบการสั่น T, สมการ 3.3-1/3.3-2): ",
        ["คอนกรีตเสริมเหล็ก (RC) — T=0.02H", "เหล็กรูปพรรณ (Steel) — T=0.03H"],
    )
    material = "RC" if mat_idx == 0 else "STEEL"
    t_method_a = calc.fundamental_period_method_a(building_height, material)
    T = ask_float(
        "คาบการสั่นพื้นฐาน T (วินาที) — ค่าเริ่มต้นคำนวณจากวิธี ก โดยประมาณ (สมการ 3.3-1/3.3-2) "
        "แก้ไขได้ถ้ามีค่าจากวิธี ข หรือจากผลวิเคราะห์ Modal",
        default=t_method_a,
    )

    try:
        if site["mode"] == "nationwide":
            sa = calc.design_spectrum_sa(T, params["SDS"], params["SD1"])
        else:
            sa = calc.design_spectrum_sa_bangkok_zone(T, site["zone"])

        cs = calc.seismic_response_coefficient(sa, importance, r_factor)
        v_base = calc.base_shear(cs, w_total)
        dist = calc.distribute_story_forces(v_base, heights, weights, T)
        k_exp = calc.vertical_distribution_exponent(T)
    except ValueError as e:
        print(f"ERROR: คำนวณไม่สำเร็จ — {e}")
        sys.exit(1)

    print("=" * 60)
    print(f"ไซต์: {site['label']}")
    print(f"ระบบโครงสร้าง: {sys_label}")
    print(f"T = {T:.4f} s   Sa = {sa:.4f} g   I = {importance}   R = {r_factor}")
    print(f"Cs = {cs:.5f}   W_total = {w_total:.2f} kN   V = {v_base:.2f} kN   k = {k_exp:.3f}")
    print(f"{'ชั้น':>4} {'Z(m)':>8} {'h(m)':>8} {'W(kN)':>10} {'Cvx':>8} {'Fx(kN)':>10}")
    for idx, (lv, w, (cvx, fx)) in enumerate(zip(story_levels, weights, dist), 1):
        h = lv["z"] - base_z
        print(f"{idx:>4} {lv['z']:>8.3f} {h:>8.3f} {w:>10.2f} {cvx:>8.4f} {fx:>10.2f}")
    print("=" * 60)

    ans = input("สร้าง Load Case EQx / EQy ในโมเดล Robot พร้อมใส่แรง Fx ที่คำนวณได้เลยหรือไม่? (y/n): ").strip().lower()
    if ans != "y":
        print("ยกเลิก — ไม่มีการแก้ไขโมเดล")
        return

    # ค่าเหล่านี้ยืนยันแล้วจากการรันจริงกับ Robot 24.0 (live COM session):
    # I_CN_SEISMIC=6, I_CAT_STATIC_LINEAR=1, I_LRT_NODE_FORCE=0,
    # ค่า FX/FY ของ node-force record อยู่ใน enum IRobotNodeForceRecordValues
    # (I_NFRV_FX / I_NFRV_FY) ไม่ใช่ IRobotLinearRecordValues ที่เดาไว้แต่แรก
    nature_seismic = resolve_constant("I_CN_SEISMIC", "I_CNT_SEISMIC")
    static_type = resolve_constant("I_CAT_STATIC_LINEAR", "I_CAT_STATIC")
    node_force_type = resolve_constant("I_LRT_NODE_FORCE")
    fx_dof = resolve_constant("I_NFRV_FX")
    fy_dof = resolve_constant("I_NFRV_FY")

    cases = robot.Project.Structure.Cases
    forces = [fx for _, fx in dist]

    num_x = next_case_number(cases)
    case_x = create_seismic_case(robot, cases, num_x, "EQx (มยผ.1301-61)", nature_seismic, static_type)
    apply_story_forces(case_x, story_levels, forces, fx_dof, node_force_type)
    print(f"สร้างเคส #{num_x} EQx (มยผ.1301-61) สำเร็จ")

    num_y = next_case_number(cases)
    case_y = create_seismic_case(robot, cases, num_y, "EQy (มยผ.1301-61)", nature_seismic, static_type)
    apply_story_forces(case_y, story_levels, forces, fy_dof, node_force_type)
    print(f"สร้างเคส #{num_y} EQy (มยผ.1301-61) สำเร็จ")

    remember_site(robot, site, params if site["mode"] == "nationwide" else None)

    print("-" * 60)
    print("เสร็จสิ้น — โปรดตรวจสอบค่าแรงที่ node ใน Robot เทียบกับตารางด้านบนก่อนใช้งานจริง")
    print("หมายเหตุ: ยังไม่ได้ใส่แรงบิดโดยบังเอิญ (Accidental Torsion, หัวข้อ 3.5.2) — "
          "ต้องเพิ่มเองหรือรันแยกอีกขั้น")


if __name__ == "__main__":
    main()
