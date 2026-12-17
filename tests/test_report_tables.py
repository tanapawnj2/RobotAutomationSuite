import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from report_tables import (Extreme, SectionInfo, combo_definition, compress_ranges, extremes_table,
                           fmt_num, sections_table)


def test_fmt_num_thousands_and_decimals():
    assert fmt_num(1937100.0, 0) == "1,937,100"
    assert fmt_num(892.6, 2) == "892.60"
    assert fmt_num(-14906.81, 2) == "-14,906.81"
    assert fmt_num(0.3, 2) == "0.30"


def test_compress_ranges():
    assert compress_ranges([1, 2, 3, 5, 7, 8, 9, 10]) == "1-3 5 7-10"
    assert compress_ranges([27, 53, 91]) == "27 53 91"
    assert compress_ranges([12, 11]) == "11-12"
    assert compress_ranges([]) == ""


def test_combo_definition_groups_equal_factors():
    factors = [(1, 1.05), (2, 1.05), (3, 1.05), (4, 1.27), (5, 1.6)]
    assert combo_definition(factors) == "1.05×(1+2+3) + 1.27×4 + 1.6×5"
    assert combo_definition([(1, 1.0), (2, 1.0)]) == "1×(1+2)"


def test_sections_table_columns_and_units():
    t = sections_table([SectionInfo("TUBS 150x150x3.2", [27, 53, 91], 1852.0, 6752200.0, 6752200.0, "STEEL Fe 24")])
    assert t.title == "Section Properties"
    assert t.headers == ["Section", "Members", "A (mm²)", "Iy (mm⁴)", "Iz (mm⁴)", "Material"]
    assert t.rows == [["TUBS 150x150x3.2", "27 53 91", "1,852", "6,752,200", "6,752,200", "STEEL Fe 24"]]
    assert t.align == ["l", "l", "r", "r", "r", "l"]
    assert sum(t.widths) == 100


def test_extremes_table_layout():
    ex = [Extreme("FX (kgf)", 15097.9, 72, "11", -14906.81, 49, "11")]
    t = extremes_table("Reactions ULS: global extremes", ex, decimals=2)
    assert t.headers == ["", "FX (kgf)"]
    assert t.rows == [["MAX", "15,097.90"], ["Node", "72"], ["Case", "11"],
                      ["MIN", "-14,906.81"], ["Node", "49"], ["Case", "11"]]


def test_ratio_table():
    from report_ratio import RatioRow
    from report_tables import ratio_table
    t = ratio_table([RatioRow(149, 1.2032, "TUBR 100x50x3.2", "STEEL Fe 24", 24.71, 42.84, "11 ULS")])
    assert t.title == "Maximum Ratio of Efficiency"
    assert t.headers == ["Member", "Section", "Material", "Lay", "Laz", "Ratio", "Case"]
    assert t.rows == [["149", "TUBR 100x50x3.2", "STEEL Fe 24", "24.71", "42.84", "1.20", "11 ULS"]]
    assert sum(t.widths) == 100


def test_ratio_table_flags_ratio_over_one():
    from report_ratio import RatioRow
    from report_tables import ratio_table
    t = ratio_table([RatioRow(149, 1.2032, "S1", "M", 1.0, 1.0, "c"),
                     RatioRow(27, 0.25, "S2", "M", 1.0, 1.0, "c")])
    assert t.danger_cells == [(0, 5)]          # (row index in rows, column index) of Ratio > 1.00


def test_materials_header_has_no_greek():
    from report_tables import MaterialInfo, materials_table
    t = materials_table([MaterialInfo("STEEL", 1, 1, 0.3, 1, 1)])
    assert "Poisson" in t.headers and not any("ν" in h for h in t.headers)
