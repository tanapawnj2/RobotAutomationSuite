import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import seismic_memory as M


def test_saved_sds_is_found_again_for_the_same_model(tmp_path):
    f = tmp_path / "sds.json"
    M.save_site(r"D:\Jobs\A\Model.rtd", sds=0.4567, sd1=0.21, path=f)
    M.save_site(r"D:\Jobs\B\Other.rtd", sds=0.3, path=f)
    got = M.load_site(r"d:\jobs\a\MODEL.rtd", path=f)          # Windows paths ignore case
    assert got["SDS"] == 0.4567 and got["SD1"] == 0.21
    assert M.load_site(r"D:\Jobs\B\Other.rtd", path=f)["SDS"] == 0.3


def test_bangkok_zone_replaces_an_old_sds(tmp_path):
    f = tmp_path / "sds.json"
    M.save_site(r"D:\m.rtd", sds=0.5, path=f)
    M.save_site(r"D:\m.rtd", sds=None, zone=5, path=f)
    got = M.load_site(r"D:\m.rtd", path=f)
    assert got["SDS"] is None and got["zone"] == 5


def test_unknown_unsaved_or_broken_gives_nothing(tmp_path):
    f = tmp_path / "sds.json"
    assert M.load_site(r"D:\m.rtd", path=f) is None              # no file yet
    M.save_site("", sds=0.5, path=f)                             # model never saved: no key
    assert not f.exists()
    f.write_text("{broken", encoding="utf-8")
    assert M.load_site(r"D:\m.rtd", path=f) is None
    M.save_site(r"D:\m.rtd", sds=0.5, path=f)                    # a broken file is replaced
    assert M.load_site(r"D:\m.rtd", path=f)["SDS"] == 0.5


def test_sds_line_round_trip():
    assert M.sds_line({"SDS": 0.45678}) == "#SDS 0.4568"
    assert M.sds_line({"SDS": None, "zone": 5}) is None
    assert M.sds_line(None) is None
