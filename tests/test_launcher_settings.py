"""First launch asks for the user's own defaults; ตั้งค่า changes them later."""
import os
import sys
import tkinter as tk
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import ROBOT_LAUNCHER as L
import report_word as rw


def _descendants(w):
    for c in w.winfo_children():
        yield c
        yield from _descendants(c)


def _fill_and(tk_root, path, first_run, button, values=None):
    fake = types.SimpleNamespace(root=tk_root, _settings_path=str(path), _set_status=lambda *a: None)
    errors = []

    def act():
        win = [c for c in tk_root.winfo_children() if isinstance(c, tk.Toplevel)][-1]
        try:
            entries = [w for w in _descendants(win) if w.winfo_class() == "TEntry"]
            texts = [w for w in _descendants(win) if isinstance(w, tk.Text)]
            assert len(entries) == 3 and len(texts) == 1      # author, cover author, cover title + address
            if values:
                for e, v in zip(entries, (values["author"], values["cover_author"], values["cover_title"])):
                    e.delete(0, "end")
                    e.insert(0, v)
                texts[0].delete("1.0", "end")
                texts[0].insert("1.0", values["address"])
            [b for b in _descendants(win) if b.winfo_class() == "TButton" and b.cget("text") == button][0].invoke()
        except BaseException as e:
            errors.append(e)
            win.destroy()
    tk_root.after(300, act)
    L.App._open_settings(fake, first_run=first_run)
    if errors:
        raise errors[0]


def test_first_launch_needs_setup_until_saved(tmp_path, tk_root):
    path = tmp_path / "settings.json"
    assert L.needs_first_run_setup(str(path))
    vals = {"author": "นายทดสอบ", "address": "99 ถนนใหม่\nกรุงเทพฯ 10500",
            "cover_author": "ABC CO., LTD.", "cover_title": "STEEL ROOF CALCULATION"}
    _fill_and(tk_root, path, True, "บันทึก", vals)
    s = rw.load_settings(str(path))
    assert {k: s[k] for k in vals} == vals and s["setup_done"]
    assert not L.needs_first_run_setup(str(path))


def test_skipping_asks_again_next_launch(tmp_path, tk_root):
    path = tmp_path / "settings.json"
    _fill_and(tk_root, path, True, "ข้ามไปก่อน")
    assert L.needs_first_run_setup(str(path))


def test_settings_button_changes_saved_defaults(tmp_path, tk_root):
    path = tmp_path / "settings.json"
    rw.save_settings(str(path), author="A", address="B", cover_author="C", cover_title="D", setup_done=True)
    vals = {"author": "A2", "address": "B2", "cover_author": "C2", "cover_title": "D2"}
    _fill_and(tk_root, path, False, "บันทึก", vals)
    s = rw.load_settings(str(path))
    assert {k: s[k] for k in vals} == vals


def test_settings_cancel_changes_nothing(tmp_path, tk_root):
    path = tmp_path / "settings.json"
    rw.save_settings(str(path), author="A", setup_done=True)
    _fill_and(tk_root, path, False, "ยกเลิก", {"author": "X", "address": "", "cover_author": "", "cover_title": ""})
    assert rw.load_settings(str(path))["author"] == "A"
