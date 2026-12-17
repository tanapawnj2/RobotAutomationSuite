"""API screen capture (no shortcut keys, toolbar or dialogs), tested against a fake Robot."""
import os
import sys
from types import SimpleNamespace

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import robot_capture_api as rca  # noqa: E402


class FakeSelection:
    def __init__(self, view):
        self.view = view
        self.text = ""

    def FromText(self, text):
        self.text = text


class FakeSelections:
    def __init__(self, view):
        self.view = view
        self.case = FakeSelection(view)

    def Get(self, kind):
        assert kind == rca.I_ST_CASE
        return self.case

    def Set(self, kind, sel):
        assert kind == rca.I_ST_CASE
        self.view.shown_case = sel.text


class FakeDisplay:
    def __init__(self):
        self.values = {}

    def Set(self, attr, value):
        self.values[attr] = value


class FakeView:
    def __init__(self, fail_on=()):
        self.Selection = FakeSelections(self)
        self.ParamsDisplay = FakeDisplay()
        self.shown_case = None
        self.redraws = []
        self.Projection = 3
        self.projection_log = []
        self.captures = []          # (name, shown case, display snapshot, update, resolution)
        self.fail_on = set(fail_on)

    def Redraw(self, flag):
        self.redraws.append(bool(flag))

    def __setattr__(self, k, v):
        if k == "Projection" and hasattr(self, "projection_log"):
            self.projection_log.append(v)
        object.__setattr__(self, k, v)

    def MakeScreenCapture(self, p):
        if p.Name in self.fail_on:
            raise RuntimeError("capture failed")
        self.captures.append((p.Name, self.shown_case, dict(self.ParamsDisplay.values), p.UpdateType, p.Resolution))


def fake_robot(cases):
    made = []

    def create(kind):
        assert kind == rca.I_CT_VIEW_SCREEN_CAPTURE_PARAMS
        p = SimpleNamespace(Name="", UpdateType=None, Resolution=None)
        made.append(p)
        return p
    coll = SimpleNamespace(Count=len(cases), Get=lambda i: cases[i - 1])
    return SimpleNamespace(CmpntFactory=SimpleNamespace(Create=create),
                           Project=SimpleNamespace(Structure=SimpleNamespace(
                               Cases=SimpleNamespace(GetAll=lambda: coll))))


def case(number, name, nature=0, type_=0):
    return SimpleNamespace(Number=number, Name=name, Nature=nature, Type=type_)


CASES = [case(1, "Self Weight"), case(2, "Live Load", nature=1),
         case(3, "Wind X+", nature=rca.NATURE_WIND), case(10, "1.2DL+1.6LL", type_=1)]


def test_capture_all_saves_structure_view_then_each_simple_case():
    view = FakeView()
    made, failed = rca.capture_all(fake_robot(CASES), view, sleep=lambda s: None, log=lambda *a: None)
    assert made == ["STRUCTURE VIEW", "1 - Self Weight", "2 - Live Load", "3 - Wind X+"]
    assert failed == []
    assert [c[0] for c in view.captures] == made
    assert [c[1] for c in view.captures[1:]] == ["1", "2", "3"]       # each case shown before its capture


def test_capture_uses_static_current_view_at_default_resolution():
    view = FakeView()
    rca.capture_all(fake_robot(CASES[:1]), view, sleep=lambda s: None, log=lambda *a: None)
    assert {(c[3], c[4]) for c in view.captures} == {(rca.I_SCUT_CURRENT_VIEW, rca.I_VSCR_DEFAULT)}


def test_display_preset_follows_case_nature():
    view = FakeView()
    rca.capture_all(fake_robot(CASES), view, sleep=lambda s: None, log=lambda *a: None)
    shots = {c[0]: c[2] for c in view.captures}
    assert shots["STRUCTURE VIEW"][rca.I_VDA_SECTIONS_SHAPE] == 1
    assert shots["STRUCTURE VIEW"][rca.I_VDA_LOADS_VALUES] == 0
    assert shots["1 - Self Weight"][rca.I_VDA_LOADS_VALUES] == 1          # dead/live: values shown
    assert shots["1 - Self Weight"][rca.I_VDA_SECTIONS_SHAPE] == 0
    assert shots["3 - Wind X+"][rca.I_VDA_LOADS_VALUES] == 0              # wind: arrows, no values
    assert shots["3 - Wind X+"][rca.I_VDA_LOADS_PRESSURE_MAP] == 1


def test_a_failed_capture_is_reported_and_the_rest_continue():
    view = FakeView(fail_on={"2 - Live Load"})
    made, failed = rca.capture_all(fake_robot(CASES), view, sleep=lambda s: None, log=lambda *a: None)
    assert made == ["STRUCTURE VIEW", "1 - Self Weight", "3 - Wind X+"]
    assert failed == ["2 - Live Load"]


def test_capture_rests_between_captures_so_robot_is_not_rushed():
    slept = []
    rca.capture_all(fake_robot(CASES), FakeView(), sleep=slept.append, log=lambda *a: None, pause=0.8)
    assert len([s for s in slept if s >= 0.8]) >= 4


def test_api_not_available_raises_so_caller_can_fall_back():
    view = SimpleNamespace(Selection=FakeSelections(None), ParamsDisplay=FakeDisplay(), Redraw=lambda f: None)
    with pytest.raises(rca.CaptureApiUnavailable):
        rca.capture_all(fake_robot(CASES), view, sleep=lambda s: None, log=lambda *a: None)


def test_capture_keeps_the_users_camera():
    view = FakeView()
    rca.capture_all(fake_robot(CASES), view, sleep=lambda s: None, log=lambda *a: None)
    assert view.redraws and not any(view.redraws)        # Redraw(True) would reset the zoom
    assert view.projection_log == []                     # projection untouched


def test_capture_can_use_a_standard_projection_fitted_once():
    view = FakeView()
    rca.capture_all(fake_robot(CASES), view, projection=rca.I_VP_XZ, sleep=lambda s: None, log=lambda *a: None)
    assert view.projection_log == [rca.I_VP_XZ]
    assert view.redraws[0] is True and not any(view.redraws[1:])   # fit once, then keep it


def test_camera_choices_start_with_the_users_own_view():
    label, proj = rca.CAMERA_CHOICES[0]
    assert proj is None and "Robot" in label
    assert {p for _, p in rca.CAMERA_CHOICES[1:]} == {rca.I_VP_3DXYZ, rca.I_VP_XZ, rca.I_VP_YZ, rca.I_VP_XY}
