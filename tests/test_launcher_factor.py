import os
import sys
import tkinter as tk
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ROBOT_LAUNCHER as L


def _descendants(w):
    for c in w.winfo_children():
        yield c
        yield from _descendants(c)


def _open_panel(tk_root, console, act):
    sent = []
    fake = types.SimpleNamespace(
        root=tk_root, send_input=lambda text="": sent.append(text), _staged_answers={},
        out_queue=types.SimpleNamespace(put=lambda s: None), stop_tool=lambda: None,
        _console_lines=console)

    errors = []

    def run():
        win = [c for c in tk_root.winfo_children() if isinstance(c, tk.Toplevel)][-1]
        try:
            act([w for w in _descendants(win) if w.winfo_class() == "TCheckbutton"])
            [b for b in _descendants(win) if b.winfo_class() == "TButton" and b.cget("text") == "ตกลง"][0].invoke()
        except BaseException as e:            # never leave the modal window open
            errors.append(e)
            win.destroy()
    tk_root.after(300, run)
    L.App._handle_combined_factor_panel(fake, "Factor Dead Load:")
    if errors:
        raise errors[0]
    return sent, fake._staged_answers


CONSOLE = ["Detected Cases:", "  Dead Load : 2 Cases [1, 2]", "  Live Load : 1 Cases [3]",
           "  Wind Load : 2 Cases ['Wind X', 'Wind Y']", "  Seismic Load : 2 Cases ['EQX', 'EQY']",
           "Factor Dead Load:"]


def test_seismic_prompt_is_a_factor_prompt():
    assert "Factor Seismic Load:" in L.FACTOR_PROMPTS


def test_unticked_row_sends_zero_and_seismic_can_be_used(tk_root):
    def act(checks):
        assert len(checks) == 4                     # Dead, Live, Wind, Seismic
        assert [c.instate(["selected"]) for c in checks] == [True, True, True, False]
        checks[2].invoke()                          # Wind off
        checks[3].invoke()                          # Seismic on
    sent, staged = _open_panel(tk_root, CONSOLE, act)
    assert sent == ["1"]
    assert staged == {"Factor Live Load:": "1", "Factor Wind Load:": "0",
                      "Factor Seismic Load:": "1", L.COMBO_TYPE_PROMPT: "0"}


def test_row_without_cases_in_the_model_is_disabled(tk_root):
    console = [l.replace("Seismic Load : 2 Cases ['EQX', 'EQY']", "Seismic Load : 0 Cases []") for l in CONSOLE]

    def act(checks):
        assert checks[3].instate(["disabled"]) and not checks[3].instate(["selected"])
    _sent, staged = _open_panel(tk_root, console, act)
    assert staged["Factor Seismic Load:"] == "0"
