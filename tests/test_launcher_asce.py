import json
import os
import sys
import tkinter as tk
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ROBOT_LAUNCHER as L
import auto_load_combination_asce7 as A


def test_asce_prompt_and_tool_are_wired():
    assert L.ASCE_CONFIG_PROMPT == A.CONFIG_PROMPT
    assert "auto_load_combination_asce7.py" in [script for _label, script in L.TOOLS]
    assert L.ASCE_CASE_ROW_RE.match("#SN 8 Snow").groups() == ("SN", "8", "Snow")


def _descendants(w):
    for c in w.winfo_children():
        yield c
        yield from _descendants(c)


def test_asce_panel_sends_roof_live_choice_and_factors(tk_root):
    sent = []
    fake = types.SimpleNamespace(
        root=tk_root, send_input=lambda text="": sent.append(text),
        out_queue=types.SimpleNamespace(put=lambda s: None), stop_tool=lambda: None,
        _generic_text_popup=lambda line: None,
        _console_lines=["#DL 1 Self weight", "#DL 2 SDL", "#LL 3 Live", "#LL 4 Roof live",
                        "#WL 5 Wind X", "#EQ 7 EQX", A.CONFIG_PROMPT])
    fake._extract_items = lambda item_re: L.App._extract_items(fake, item_re)

    def act():
        win = [c for c in tk_root.winfo_children() if isinstance(c, tk.Toplevel)][-1]
        boxes = [w for w in _descendants(win) if isinstance(w, tk.Listbox)]
        assert len(boxes) == 6                       # D, L, Lr, S, W, E
        boxes[2].selection_set(1)                    # Roof live is Lr
        [b for b in _descendants(win) if b.winfo_class() == "TButton"
         and "สร้าง Combination" in str(b.cget("text"))][0].invoke()
    tk_root.after(300, act)
    L.App._handle_asce_combo_config(fake, A.CONFIG_PROMPT)
    cfg = json.loads(sent[0])
    assert cfg["method"] == "LRFD"
    assert cfg["groups"] == ["GRAVITY", "WIND", "SEISMIC"]
    assert (cfg["dl_nums"], cfg["ll_nums"], cfg["lr_nums"]) == ([1, 2], [3], [4])
    assert (cfg["sn_nums"], cfg["wl_nums"], cfg["eq_nums"], cfg["sds"]) == ([], [5], [7], 0.0)
    assert cfg["factors"]["L2"] == {"D": 1.2, "L": 1.6, "X": 0.5}


def test_asce_panel_prefills_sds_from_auto_seismic(tk_root):
    sent = []
    fake = types.SimpleNamespace(
        root=tk_root, send_input=lambda text="": sent.append(text),
        out_queue=types.SimpleNamespace(put=lambda s: None), stop_tool=lambda: None,
        _generic_text_popup=lambda line: None,
        _console_lines=["#SDS 0.4568", "#DL 1 Self weight", "#EQ 7 EQX", A.CONFIG_PROMPT])
    fake._extract_items = lambda item_re: L.App._extract_items(fake, item_re)

    def act():
        win = [c for c in tk_root.winfo_children() if isinstance(c, tk.Toplevel)][-1]
        [b for b in _descendants(win) if b.winfo_class() == "TButton"
         and "สร้าง Combination" in str(b.cget("text"))][0].invoke()
    tk_root.after(300, act)
    L.App._handle_asce_combo_config(fake, A.CONFIG_PROMPT)
    assert json.loads(sent[0])["sds"] == 0.4568
