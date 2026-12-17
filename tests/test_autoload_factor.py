"""AUTO LOAD_FACTOR: one round of user factors -> the combinations it makes."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import autoloadcombination_Definefactor as F

W = [(5, "Wind X"), (6, "Wind Y")]
E = [(7, "EQX"), (8, "EQY")]


def test_seismic_makes_one_combo_per_seismic_case():
    assert F.plan_round(1.2, 1.0, 0, 1.0, W, E) == [
        ("1.2DL+LL+(EQX)", None, 7), ("1.2DL+LL+(EQY)", None, 8)]


def test_wind_only_as_before():
    assert F.plan_round(0.9, 0, 1.6, 0, W, E) == [
        ("0.9DL+1.6(Wind X)", 5, None), ("0.9DL+1.6(Wind Y)", 6, None)]


def test_no_lateral_load_gives_one_gravity_combo():
    assert F.plan_round(1.4, 1.7, 0, 0, W, E) == [("1.4DL+1.7LL", None, None)]


def test_wind_and_seismic_together_pair_each_case():
    assert [n for n, _, _ in F.plan_round(1, 0, 1, 1, W[:1], E)] == [
        "DL+(Wind X)+(EQX)", "DL+(Wind X)+(EQY)"]


def test_seismic_factor_ignored_without_seismic_cases():
    assert F.plan_round(1, 1, 0, 1.0, W, []) == [("DL+LL", None, None)]
