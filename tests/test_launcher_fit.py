"""Popups must fit whatever screen the launcher runs on (other PCs have smaller or
scaled screens): too-tall content scrolls, the button bar always stays visible and the
window is kept inside the usable screen area."""
import os
import re
import sys
import tkinter as tk
from tkinter import ttk

import pytest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ROBOT_LAUNCHER as L


@pytest.fixture
def root(tk_root):
    _tk = tk_root
    _tk.geometry("300x200+0+0")
    _tk.update()
    yield _tk
    for w in _tk.winfo_children():
        w.destroy()


def _popup(root, rows):
    win = tk.Toplevel(root)
    body = L.popup_body(win)
    for i in range(rows):
        ttk.Label(body, text=f"row {i}", padding=4).pack(anchor="w")
    btns = ttk.Frame(win, padding=16)
    btns.pack(fill="x")
    ttk.Button(btns, text="OK").pack(side="right")
    return win, btns


def test_tall_popup_scrolls_and_keeps_buttons_on_screen(root):
    area = (0, 0, 1000, 500)
    win, btns = _popup(root, 80)
    L.fit_popup(win, area=area)
    win.update()
    outer, canvas, vsb, inner = win._scroll
    assert win.winfo_height() <= area[3] - area[1]
    assert inner.winfo_reqheight() > canvas.winfo_height()          # needs scrolling
    assert vsb.winfo_ismapped()
    assert btns.winfo_y() + btns.winfo_height() <= win.winfo_height()  # buttons visible
    assert win.winfo_rooty() >= area[1] and win.winfo_rooty() + win.winfo_height() <= area[3]
    assert win.resizable() == (True, True)


def test_short_popup_shows_everything_without_scrollbar(root):
    win, btns = _popup(root, 3)
    L.fit_popup(win, area=(0, 0, 1000, 800))
    win.update()
    outer, canvas, vsb, inner = win._scroll
    assert not vsb.winfo_ismapped()
    assert canvas.winfo_height() >= inner.winfo_reqheight()


def test_popup_is_kept_inside_the_screen_area(root):
    root.geometry("300x200+1600+900")                   # launcher near the corner
    root.update()
    win = tk.Toplevel(root)
    ttk.Label(win, text="x" * 80, padding=40).pack()
    L.fit_popup(win, area=(0, 0, 1280, 720))
    win.update()
    assert 0 <= win.winfo_rootx() and win.winfo_rootx() + win.winfo_width() <= 1280
    assert 0 <= win.winfo_rooty() and win.winfo_rooty() + win.winfo_height() <= 720


def test_every_launcher_popup_is_fitted():
    src = open(L.__file__, encoding="utf-8").read()
    made = len(re.findall(r"= tk\.Toplevel\(", src))
    fitted = len(re.findall(r"(?<!def )\bfit_popup\((?:win|sub)\b", src))
    assert made and fitted == made


def test_main_window_with_console_fits_a_short_screen(root, monkeypatch):
    # keep this test last: App binds itself to the shared root
    monkeypatch.setattr(L, "work_area", lambda w: (0, 0, 1093, 500))
    app = L.App(root, first_run_check=False)
    root.geometry("+50+40")
    app._set_console_visible(True)
    root.update()
    assert root.winfo_rooty() + root.winfo_height() <= 500
    assert app.console.winfo_ismapped()
