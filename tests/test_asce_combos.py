"""ASCE 7-16 load combinations (2.3 LRFD, 2.4 ASD) planned without Robot."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import auto_load_combination_asce7 as A

CASES = {"D": [(1, "Self weight"), (2, "SDL")], "L": [(3, "Live")], "Lr": [(4, "Roof live")],
         "S": [], "W": [(5, "Wind X"), (6, "Wind Y")], "E": [(7, "EQX")]}
ALL = ["GRAVITY", "WIND", "SEISMIC"]


def names(plan):
    return [p.name for p in plan]


def test_lrfd_gravity_with_roof_live():
    plan = A.plan_combos("LRFD", ["GRAVITY"], CASES)
    assert names(plan) == ["1.4DL", "1.2DL+1.6LL+0.5(Roof live)", "1.2DL+1.6(Roof live)+1LL"]
    assert plan[1].pairs == [(1, 1.2), (2, 1.2), (3, 1.6), (4, 0.5)]
    assert all(p.ctype == A.ULS for p in plan)


def test_lrfd_wind_loops_each_wind_case():
    plan = A.plan_combos("LRFD", ["WIND"], CASES)
    assert names(plan) == [
        "1.2DL+1.6(Roof live)+0.5(Wind X)", "1.2DL+1.6(Roof live)+0.5(Wind Y)",
        "1.2DL+1(Wind X)+1LL+0.5(Roof live)", "1.2DL+1(Wind Y)+1LL+0.5(Roof live)",
        "0.9DL+1(Wind X)", "0.9DL+1(Wind Y)"]


def test_lrfd_seismic_adds_vertical_seismic_to_dead_load():
    plan = A.plan_combos("LRFD", ["SEISMIC"], CASES, sds=0.5)      # Ev = 0.2*0.5 D = 0.1D
    assert names(plan) == ["1.3DL+1(EQX)+1LL", "0.8DL+1(EQX)"]
    assert plan[0].pairs == [(1, 1.3), (2, 1.3), (7, 1.0), (3, 1.0)]


def test_asd_all_groups():
    plan = A.plan_combos("ASD", ALL, CASES)
    assert names(plan) == [
        "1DL", "1DL+1LL", "1DL+1(Roof live)", "1DL+0.75LL+0.75(Roof live)",
        "1DL+0.6(Wind X)", "1DL+0.6(Wind Y)",
        "1DL+0.75LL+0.45(Wind X)+0.75(Roof live)", "1DL+0.75LL+0.45(Wind Y)+0.75(Roof live)",
        "0.6DL+0.6(Wind X)", "0.6DL+0.6(Wind Y)",
        "1DL+0.7(EQX)", "1DL+0.525(EQX)+0.75LL", "0.6DL+0.7(EQX)"]
    assert all(p.ctype == A.SLS for p in plan)


def test_roof_live_or_snow_combos_are_skipped_when_neither_exists():
    cases = dict(CASES, Lr=[], S=[])
    assert names(A.plan_combos("LRFD", ["GRAVITY"], cases)) == ["1.4DL", "1.2DL+1.6LL"]
    assert names(A.plan_combos("ASD", ["GRAVITY"], cases)) == ["1DL", "1DL+1LL"]


def test_snow_counts_as_roof_load_and_in_seismic():
    cases = dict(CASES, Lr=[], S=[(8, "Snow")])
    assert "1.2DL+1.6LL+0.5(Snow)" in names(A.plan_combos("LRFD", ["GRAVITY"], cases))
    assert names(A.plan_combos("LRFD", ["SEISMIC"], cases))[0] == "1.2DL+1(EQX)+1LL+0.2(Snow)"


def test_edited_factor_is_used():
    plan = A.plan_combos("LRFD", ["GRAVITY"], CASES, factors={"L2": {"L": 1.7}})
    assert plan[1].name == "1.2DL+1.7LL+0.5(Roof live)"


def test_every_template_key_is_unique_and_terms_known():
    for method, templates in A.COMBO_TEMPLATES.items():
        keys = [t["key"] for t in templates]
        assert len(keys) == len(set(keys))
        for t in templates:
            assert {s for s, _ in t["terms"]} <= {"D", "L", "X", "S", "W", "E", "Ev"}
