"""Read-only readers of the open Robot model for the report's own tables.

Nothing here changes the model or runs a calculation: labels, cases and the stored
results are only read. Robot's API works in SI (N, m, Pa, rad); values are converted
to the report units kgf, kgf·m, mm, kgf/cm², Deg. Extremes come from Robot's own
Results.Extremes server (12 calls per table) instead of looping over every node.
"""
import math
from collections import Counter

import report_tables as rt

N_PER_KGF = 9.80665
PA_PER_KGF_CM2 = 98066.5

I_LT_BAR_SECTION, I_LT_MATERIAL = 3, 8
I_BSDV_AX, I_BSDV_IY, I_BSDV_IZ = 0, 4, 5
I_CT_SIMPLE, I_CT_COMBINATION, I_CT_CODE_COMBINATION = 0, 1, 2
I_ST_NODE, I_ST_CASE = 0, 2
I_CT_EXTREME_PARAMS = 42

NATURES = {0: "Dead", 1: "Live", 2: "Wind", 3: "Snow", 4: "Temperature", 5: "Accidental", 6: "Seismic"}
ANALYSES = {1: "Static - Linear", 2: "Static - Nonlinear", 3: "Static - Incremental", 4: "Buckling",
            11: "Modal", 12: "Spectral", 13: "Seismic", 14: "Harmonic", 20: "Time History"}
COMBO_KINDS = {0: "ULS", 1: "SLS", 2: "ACC", 3: "SEI"}

_TO_KGF = 1 / N_PER_KGF
_TO_MM = 1000.0
_TO_DEG = 180 / math.pi
# (column header, IRobotExtremeValueType, factor from SI)
REACTIONS = [("FX (kgf)", 109, _TO_KGF), ("FY (kgf)", 110, _TO_KGF), ("FZ (kgf)", 111, _TO_KGF),
             ("MX (kgf·m)", 112, _TO_KGF), ("MY (kgf·m)", 113, _TO_KGF), ("MZ (kgf·m)", 114, _TO_KGF)]
DISPLACEMENTS = [("UX (mm)", 141, _TO_MM), ("UY (mm)", 142, _TO_MM), ("UZ (mm)", 143, _TO_MM),
                 ("RX (Deg)", 144, _TO_DEG), ("RY (Deg)", 145, _TO_DEG), ("RZ (Deg)", 146, _TO_DEG)]


def _dynamic(obj):
    """Late-bound view of a COM object, so properties of the derived interface
    (simple case, combination, section data ...) are reachable."""
    import win32com.client.dynamic as dyn
    return dyn.Dispatch(obj)


def _items(col):
    return [col.Get(i) for i in range(1, col.Count + 1)]


def read_cases(robot, late=_dynamic) -> tuple[list, list]:
    """(simple cases as CaseInfo, combinations as ComboInfo), in Robot's order."""
    cases, combos = [], []
    for c in _items(robot.Project.Structure.Cases.GetAll()):
        if c.Type == I_CT_SIMPLE:
            s = late(c)
            cases.append(rt.CaseInfo(s.Number, s.Name, NATURES.get(s.Nature, str(s.Nature)),
                                     ANALYSES.get(s.AnalizeType, str(s.AnalizeType))))
        elif c.Type in (I_CT_COMBINATION, I_CT_CODE_COMBINATION):
            k = late(c)
            try:
                factors = [(f.CaseNumber, f.Factor) for f in (late(x) for x in _items(k.CaseFactors))]
            except AttributeError:
                factors = None          # Robot's automatic code combination: no factor list
            combos.append(rt.ComboInfo(k.Number, k.Name, _combo_kind(k), factors))
    return cases, combos


def _combo_kind(k) -> str:
    """ULS / SLS / ...; automatic code combinations may not expose CombinationType,
    their names ('ULS+', 'SLS-') still tell."""
    try:
        return COMBO_KINDS.get(k.CombinationType, "?")
    except AttributeError:
        name = str(k.Name).upper()
        return next((v for v in COMBO_KINDS.values() if name.startswith(v)), "?")


def read_sections(robot, late=_dynamic) -> tuple[list, list]:
    """(SectionInfo per section in use, MaterialInfo per material in use)."""
    st = robot.Project.Structure
    members, mats = {}, {}
    for b in (late(x) for x in _items(st.Bars.GetAll())):
        sec = b.GetLabelName(I_LT_BAR_SECTION)
        if sec:
            members.setdefault(sec, []).append(b.Number)
            mats.setdefault(sec, Counter())[b.GetLabelName(I_LT_MATERIAL)] += 1
    sections = []
    for name in sorted(members):
        d = late(st.Labels.Get(I_LT_BAR_SECTION, name).Data)
        material = mats[name].most_common(1)[0][0]
        sections.append(rt.SectionInfo(name, sorted(members[name]), d.GetValue(I_BSDV_AX) * 1e6,
                                       d.GetValue(I_BSDV_IY) * 1e12, d.GetValue(I_BSDV_IZ) * 1e12, material))
    materials = []
    for name in sorted({s.material for s in sections if s.material}):
        m = late(st.Labels.Get(I_LT_MATERIAL, name).Data)
        materials.append(rt.MaterialInfo(name, m.E / PA_PER_KGF_CM2, m.Kirchoff / PA_PER_KGF_CM2, m.NU,
                                         m.RO / N_PER_KGF, m.RE / PA_PER_KGF_CM2))
    return sections, materials


def read_extremes(robot, components: list, case_numbers: list, late=_dynamic) -> list:
    """Global max/min over all nodes and the given cases, one Extreme per component."""
    st = robot.Project.Structure
    server = st.Results.Extremes
    out = []
    for header, value_type, scale in components:
        params = late(robot.CmpntFactory.Create(I_CT_EXTREME_PARAMS))
        # the params start with no selections: build them and Set() them in
        params.Selection.Set(I_ST_NODE, st.Selections.CreateFull(I_ST_NODE))
        cases = st.Selections.Create(I_ST_CASE)
        cases.FromText(" ".join(map(str, case_numbers)))
        params.Selection.Set(I_ST_CASE, cases)
        params.ValueType = value_type
        hi, lo = late(server.MaxValue(params)), late(server.MinValue(params))
        out.append(rt.Extreme(header, hi.Value * scale, hi.Node, str(hi.Case),
                              lo.Value * scale, lo.Node, str(lo.Case)))
    return out


def _cases_note(numbers: list) -> str:
    return "Cases: " + ", ".join(rt.compress_ranges(numbers).split())


def read_data_tables(robot, late=_dynamic, pause: float = 1.0, sleep=None) -> list:
    """All six report tables, read in four steps with a rest between them so Robot
    is never flooded. Raises on any read error; the caller then falls back to
    Robot's own tables."""
    import time
    rest = sleep or time.sleep
    sections, materials = read_sections(robot, late)
    rest(pause)
    cases, combos = read_cases(robot, late)
    simple = [c.number for c in cases]
    uls = simple + [c.number for c in combos if c.kind == "ULS"]
    sls = simple + [c.number for c in combos if c.kind == "SLS"]
    rest(pause)
    reactions = read_extremes(robot, REACTIONS, uls, late)
    rest(pause)
    displacements = read_extremes(robot, DISPLACEMENTS, sls, late)
    return [rt.sections_table(sections), rt.materials_table(materials), rt.cases_table(cases),
            rt.combos_table(combos),
            rt.extremes_table("Reactions ULS: global extremes", reactions, 2, _cases_note(uls)),
            rt.extremes_table("Displacements SLS: global extremes", displacements, 2, _cases_note(sls))]
