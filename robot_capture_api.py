"""Screen captures through the Robot API only: no shortcut keys, toolbar combobox or
Screen Capture dialog, so it does not depend on the Robot version's UI, on a shortcut
set up on one PC, or on which window is in front.

capture_all() saves "STRUCTURE VIEW" and one "<n> - <case name>" capture per simple
load case, with the same display presets the UI-driven capture used.
"""
import time

# RobotOM constants (official enum values, the same in every Robot version)
I_CT_VIEW_SCREEN_CAPTURE_PARAMS = 51
I_SCUT_UPDATED_UPON_PRINTING = 1
I_SCUT_CURRENT_VIEW = 2
I_VSCR_DEFAULT = 0
I_ST_CASE = 2
I_VP_XY, I_VP_XZ, I_VP_YZ, I_VP_3DXYZ = 0, 1, 2, 3

# AUTOREPORT panel: camera for every capture. None = the view exactly as the user set
# it up in Robot (rotation and zoom kept); otherwise a standard projection fitted once.
CAMERA_CHOICES = [
    ("มุมที่จัดไว้ใน Robot ตอนนี้ (หมุน/ซูมใน Robot เองก่อนกด สร้างเล่ม)", None),
    ("3D", I_VP_3DXYZ),
    ("ด้าน XZ", I_VP_XZ),
    ("ด้าน YZ", I_VP_YZ),
    ("ด้านบน XY", I_VP_XY),
]

I_VDA_SECTIONS_COLORS = 12
I_VDA_SECTIONS_SHAPE = 14
I_VDA_LOADS_VALUES = 18
I_VDA_FE_PANEL_INTERIOR = 34
I_VDA_LOADS_SYMBOLS_CONCENTRATED = 68
I_VDA_LOADS_SYMBOLS_LINEAR = 69
I_VDA_LOADS_SYMBOLS_PLANAR = 70
I_VDA_FE_CLADDING_INTERIOR = 87
I_VDA_FE_FE_INTERIOR = 88
I_VDA_LOADS_PRESSURE_MAP = 117

NATURE_WIND = 2
TYPE_SIMPLE = 0
STRUCTURE_VIEW = "STRUCTURE VIEW"

_LOADS = (I_VDA_LOADS_SYMBOLS_CONCENTRATED, I_VDA_LOADS_SYMBOLS_LINEAR,
          I_VDA_LOADS_SYMBOLS_PLANAR, I_VDA_LOADS_PRESSURE_MAP)
_PANELS = (I_VDA_FE_PANEL_INTERIOR, I_VDA_FE_CLADDING_INTERIOR, I_VDA_FE_FE_INTERIOR)
_SECTIONS = (I_VDA_SECTIONS_SHAPE, I_VDA_SECTIONS_COLORS)


def _preset(sections: int, loads: int, values: int, panels: int) -> list[tuple[int, int]]:
    return ([(a, sections) for a in _SECTIONS] + [(a, loads) for a in _LOADS]
            + [(I_VDA_LOADS_VALUES, values)] + [(a, panels) for a in _PANELS])


# whole structure: section shapes + colour legend, no loads
PRESET_STRUCTURE = _preset(sections=1, loads=0, values=0, panels=0)
# dead / live / other cases: load symbols with values, panel interiors
PRESET_GENERAL = _preset(sections=0, loads=1, values=1, panels=1)
# wind: pressure arrows without numbers (the maps read better that way)
PRESET_WIND = _preset(sections=0, loads=1, values=0, panels=1)


class CaptureApiUnavailable(RuntimeError):
    """This Robot's view has no MakeScreenCapture; use the UI-driven capture."""


def api_view(robot, view=None):
    """View 1 with the IRobotView3 interface (MakeScreenCapture)."""
    if view is None:
        view = robot.Project.ViewMngr.GetView(1)
        try:
            import win32com.client
            view = win32com.client.CastTo(view, "IRobotView3")
        except Exception:
            import win32com.client.dynamic
            view = win32com.client.dynamic.Dispatch(view._oleobj_)
    return view


def _has_capture(view) -> bool:
    try:
        return callable(getattr(view, "MakeScreenCapture"))
    except Exception:
        return False


def apply_preset(view, preset) -> None:
    pd = view.ParamsDisplay
    for attr, value in preset:
        pd.Set(attr, value)


def show_case(view, number: int) -> None:
    sel = view.Selection.Get(I_ST_CASE)
    sel.FromText(str(number))
    view.Selection.Set(I_ST_CASE, sel)


def make_capture(robot, view, name: str) -> None:
    p = robot.CmpntFactory.Create(I_CT_VIEW_SCREEN_CAPTURE_PARAMS)
    p.Name = name
    p.UpdateType = I_SCUT_CURRENT_VIEW          # a picture of the view as it is now
    p.Resolution = I_VSCR_DEFAULT
    view.MakeScreenCapture(p)


def capture_all(robot, view=None, *, projection=None, pause: float = 0.8, sleep=time.sleep, log=print):
    """-> (labels saved, labels that failed). Raises CaptureApiUnavailable before
    touching anything when this Robot has no MakeScreenCapture.
    projection None keeps the user's camera; Redraw(True) is only used to fit a
    chosen standard projection once (it resets the zoom)."""
    view = api_view(robot, view)
    if not _has_capture(view):
        raise CaptureApiUnavailable("IRobotView3.MakeScreenCapture not available")
    made, failed = [], []
    if projection is not None:
        view.Projection = projection
        view.Redraw(True)
        sleep(pause)

    def shoot(label, preset, case_no=None):
        try:
            if case_no is not None:
                show_case(view, case_no)
            apply_preset(view, preset)
            view.Redraw(False)                 # False: keep the camera (True resets the zoom)
            sleep(pause)                       # let Robot finish drawing
            make_capture(robot, view, label)
            made.append(label)
            log(f"    [ok] saved as {label!r}")
        except Exception as e:
            failed.append(label)
            log(f"    [warn] capture {label!r} failed: {e}")
        sleep(pause)

    log("\n[step 1/2] STRUCTURE VIEW")
    shoot(STRUCTURE_VIEW, PRESET_STRUCTURE)
    log("\n[step 2/2] per-case captures")
    coll = robot.Project.Structure.Cases.GetAll()
    for i in range(1, coll.Count + 1):
        c = coll.Get(i)
        if c.Type != TYPE_SIMPLE:
            log(f"  skip: #{c.Number} {c.Name!r} (not simple, Type={c.Type})")
            continue
        wind = c.Nature == NATURE_WIND
        log(f"\n  case #{c.Number} {c.Name!r}  [{'WIND' if wind else 'GENERAL'}]")
        shoot(f"{c.Number} - {c.Name}", PRESET_WIND if wind else PRESET_GENERAL, c.Number)
    log(f"\n[summary] captured={len(made)} failed={len(failed)}")
    return made, failed
