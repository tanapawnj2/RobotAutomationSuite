"""report_data: read-only model readers for the custom tables, checked against a fake
Robot object tree (SI units in, report units out) so the live run needs no guessing."""
import math
import os
import sys
from types import SimpleNamespace as NS

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import report_data as rd


class Col:
    """Robot collections: 1-based Get(i) + Count."""
    def __init__(self, items):
        self.items = list(items)
        self.Count = len(self.items)

    def Get(self, i):
        return self.items[i - 1]


class Bar:
    def __init__(self, number, section, material):
        self.Number = number
        self._labels = {3: section, 8: material}

    def GetLabelName(self, kind):
        return self._labels[kind]


class Labels:
    def __init__(self, data):
        self.data = data            # {(kind, name): data object}

    def Get(self, kind, name):
        return NS(Data=self.data[(kind, name)])


class Section:
    def __init__(self, ax, iy, iz):
        self.values = {0: ax, 4: iy, 5: iz}

    def GetValue(self, attr):
        return self.values[attr]


class Selection:
    def __init__(self, kind, text=None):
        self.kind, self.text = kind, text

    def FromText(self, text):
        self.text = text


class Selections:
    def Create(self, kind):
        return Selection(kind)

    def CreateFull(self, kind):
        return Selection(kind, "all")


class Params:
    """Like Robot: Selection.Get() fails until a selection was Set()."""
    def __init__(self):
        self.sels = {}
        self.Selection = NS(Set=self._set, Get=self._get)
        self.ValueType = None

    def _set(self, kind, sel):
        assert sel.kind == kind
        self.sels[kind] = sel

    def _get(self, kind):
        if kind not in self.sels:
            raise RuntimeError("com_error: Exception occurred")
        return self.sels[kind]


class Extremes:
    """Max/Min over {value_type: [(value, node, case)]}, only of the selected cases."""
    def __init__(self, table):
        self.table = table
        self.calls = []

    def _pick(self, params, fn):
        cases = {int(c) for c in params.sels[2].text.split()}
        self.calls.append((params.ValueType, params.sels[0].text, params.sels[2].text))
        v, n, c = fn([t for t in self.table[params.ValueType] if t[2] in cases], key=lambda t: t[0])
        return NS(Value=v, Node=n, Case=c)

    def MaxValue(self, params):
        return self._pick(params, max)

    def MinValue(self, params):
        return self._pick(params, min)


def simple(n, name, nature, analysis=1):
    return NS(Number=n, Name=name, Type=0, Nature=nature, AnalizeType=analysis)


def combo(n, name, ctype, factors):
    return NS(Number=n, Name=name, Type=1, CombinationType=ctype,
              CaseFactors=Col([NS(CaseNumber=c, Factor=f) for c, f in factors]))


KGF = 9.80665


def fake_robot():
    react = {109 + k: [(1000 * KGF * (k + 1), 3, 4), (-500 * KGF, 7, 1), (9e9, 9, 5)] for k in range(6)}
    displ = {141 + k: [(0.0021, 30, 5), (-0.0105, 31, 5), (-1.0, 2, 1)] for k in range(3)}
    displ.update({144 + k: [(math.radians(0.5), 8, 5), (-math.radians(0.25), 9, 1)] for k in range(3)})
    structure = NS(
        Cases=NS(GetAll=lambda: Col([
            simple(1, "Self Weight", 0), simple(2, "Live", 1), simple(3, "Wind X+", 2),
            combo(4, "1.4DL+1.7LL", 0, [(1, 1.4), (2, 1.7)]),
            combo(5, "DL+LL", 1, [(1, 1.0), (2, 1.0)])])),
        Bars=NS(GetAll=lambda: Col([Bar(1, "TUBR 100x50x3.2", "STEEL Fe 24"),
                                    Bar(2, "TUBR 100x50x3.2", "STEEL Fe 24"),
                                    Bar(3, "TUBS 150x150x3.2", "STEEL Fe 24"),
                                    Bar(4, "TUBR 100x50x3.2", "STEEL Fe 24")])),
        Labels=Labels({
            (3, "TUBR 100x50x3.2"): Section(892.6e-6, 1187240e-12, 395190e-12),
            (3, "TUBS 150x150x3.2"): Section(1852e-6, 6752200e-12, 6752200e-12),
            (8, "STEEL Fe 24"): NS(E=2100000 * 98066.5, Kirchoff=784204.05 * 98066.5, NU=0.3,
                                   RO=7850 * KGF, RE=2400 * 98066.5)}),
        Selections=Selections(),
        Results=NS(Extremes=Extremes({**react, **displ})))
    return NS(Project=NS(Structure=structure), CmpntFactory=NS(Create=lambda kind: Params()))


def test_read_cases_and_combos():
    cases, combos = rd.read_cases(fake_robot(), late=lambda o: o)
    assert [(c.number, c.name, c.nature, c.analysis) for c in cases] == [
        (1, "Self Weight", "Dead", "Static - Linear"), (2, "Live", "Live", "Static - Linear"),
        (3, "Wind X+", "Wind", "Static - Linear")]
    assert [(c.number, c.kind, c.factors) for c in combos] == [
        (4, "ULS", [(1, 1.4), (2, 1.7)]), (5, "SLS", [(1, 1.0), (2, 1.0)])]


def test_read_sections_groups_members_and_converts_units():
    sections, materials = rd.read_sections(fake_robot(), late=lambda o: o)
    tubr = sections[0]
    assert (tubr.name, tubr.members, tubr.material) == ("TUBR 100x50x3.2", [1, 2, 4], "STEEL Fe 24")
    assert tubr.ax_mm2 == pytest.approx(892.6)
    assert tubr.iy_mm4 == pytest.approx(1187240)
    assert sections[1].members == [3]
    m = materials[0]
    assert (m.name, m.nu) == ("STEEL Fe 24", 0.3)
    assert m.e_kgf_cm2 == pytest.approx(2100000)
    assert m.g_kgf_cm2 == pytest.approx(784204.05)
    assert m.density_kgf_m3 == pytest.approx(7850)
    assert m.fy_kgf_cm2 == pytest.approx(2400)


def test_reaction_extremes_use_only_given_cases_and_kgf():
    robot = fake_robot()
    ext = rd.read_extremes(robot, rd.REACTIONS, [1, 4], late=lambda o: o)
    assert [e.component for e in ext] == ["FX (kgf)", "FY (kgf)", "FZ (kgf)",
                                          "MX (kgf·m)", "MY (kgf·m)", "MZ (kgf·m)"]
    fx = ext[0]
    assert (fx.max_value, fx.max_node, fx.max_case) == (pytest.approx(1000), 3, "4")
    assert (fx.min_value, fx.min_node, fx.min_case) == (pytest.approx(-500), 7, "1")
    assert robot.Project.Structure.Results.Extremes.calls[0] == (109, "all", "1 4")


def test_displacement_extremes_in_mm_and_degrees():
    ext = rd.read_extremes(fake_robot(), rd.DISPLACEMENTS, [5], late=lambda o: o)
    ux, rx = ext[0], ext[3]
    assert (ux.component, ux.max_value, ux.min_value) == ("UX (mm)", pytest.approx(2.1), pytest.approx(-10.5))
    assert (rx.component, rx.max_value, rx.max_node) == ("RX (Deg)", pytest.approx(0.5), 8)


def test_read_data_tables_builds_all_six_with_case_notes():
    rests = []
    tables = rd.read_data_tables(fake_robot(), late=lambda o: o, pause=0.4, sleep=rests.append)
    assert rests == [0.4] * 3                       # a rest between the four reading steps
    assert [t.title for t in tables] == ["Section Properties", "Materials", "Load Cases", "Load Combinations",
                                         "Reactions ULS: global extremes", "Displacements SLS: global extremes"]
    assert tables[4].note == "Cases: 1-4"
    assert tables[5].note == "Cases: 1-3, 5"


class CodeCombo:
    """Robot's automatic code combination (Type 2, e.g. 'ULS+'): no CaseFactors."""
    def __init__(self, n, name, ctype=None):
        self.Number, self.Name, self.Type = n, name, 2
        self._ctype = ctype

    @property
    def CaseFactors(self):
        raise AttributeError("<unknown>.CaseFactors")

    @property
    def CombinationType(self):
        if self._ctype is None:
            raise AttributeError("<unknown>.CombinationType")
        return self._ctype


def test_read_cases_keeps_code_combinations_without_factors():
    robot = fake_robot()
    base = robot.Project.Structure.Cases.GetAll().items
    robot.Project.Structure.Cases = NS(GetAll=lambda: Col(base + [CodeCombo(29, "ULS+", 0), CodeCombo(32, "SLS-")]))
    cases, combos = rd.read_cases(robot, late=lambda o: o)
    assert [(c.number, c.kind, c.factors) for c in combos][-2:] == [(29, "ULS", None), (32, "SLS", None)]


def test_combos_table_describes_code_combinations():
    import report_tables as rt
    t = rt.combos_table([rt.ComboInfo(4, "1.4DL", "ULS", [(1, 1.4)]), rt.ComboInfo(29, "ULS+", "ULS", None)])
    assert t.rows[1][3] == rt.CODE_COMBINATION_TEXT
