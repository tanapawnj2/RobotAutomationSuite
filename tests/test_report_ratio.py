import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from report_ratio import RatioRow, default_texts, format_row, parse_row, section_type, select_members

SAFE_ANALYSIS = "โครงสร้างมี Ratio of Efficiency น้อยกว่า 1.00 ถือว่าปลอดภัย"
SAFE_SUMMARY = "สามารถก่อสร้างได้อย่างปลอดภัย"


def row(member, section, ratio):
    return RatioRow(member, ratio, section, "STEEL Fe 24", 1.0, 2.0, "10 ULS /1/")


SAMPLE = [
    row(149, "TUBR 100x50x3.2", 1.20),
    row(165, "TUBR 100x50x3.2", 1.08),
    row(171, "TUBR 100x50x4.5", 0.89),
    row(27, "TUBS 150x150x3.2", 0.25),
]


def test_section_type_common():
    assert section_type("TUBS 100x100x3.2") == "TUBS"
    assert section_type("LE 50x50x5") == "LE"
    assert section_type("C 100x50x5") == "C"


def test_section_type_edge_names():
    assert section_type("2L 50x50x5") == "2L"
    assert section_type("HE200A") == "HE"
    assert section_type("  tubr 100x50 ") == "TUBR"


def test_select_mode1_per_size():
    assert [r.member for r in select_members(SAMPLE, 1)] == [149, 171, 27]


def test_select_mode2_per_type():
    assert [r.member for r in select_members(SAMPLE, 2)] == [149, 27]


def test_select_mode3_top4():
    rows = [row(13, "LE 50x50x5", 0.19), row(14, "LE 50x50x5", 0.19), row(16, "LE 50x50x5", 0.10),
            row(15, "LE 50x50x5", 0.10), row(20, "TUBR 100x50", 0.09)]
    assert [r.member for r in select_members(rows, 3)] == [13, 14, 15, 16]


def test_select_members_empty():
    for mode in (1, 2, 3):
        assert select_members([], mode) == []


def test_default_texts_safe():
    assert default_texts([row(1, "LE 50x50x5", 0.99)]) == (SAFE_ANALYSIS, SAFE_SUMMARY)


def test_default_texts_unsafe():
    assert default_texts(SAMPLE) == ("", "")
    assert default_texts([]) == ("", "")


def test_row_roundtrip():
    r = RatioRow(149, 1.2034, "TUBR 100x50x3.2", "STEEL Fe 24", 24.71, 42.84,
                 "11 1.05DL+1.27LL+1.6(Wind X- 33 m/s (f =1.00) Simulation) ลมแรง")
    assert parse_row(format_row(r)) == r
    assert parse_row("hello") is None


def test_parse_member_list():
    from report_ratio import parse_member_list
    assert parse_member_list("167 161, 11,175") == [167, 161, 11, 175]
    assert parse_member_list(" 12  x 12 7 ") == [12, 7]
    assert parse_member_list("") == []


def test_default_status_from_ratio():
    from report_ratio import default_status
    assert default_status([row(1, "LE 50x50x5", 0.99)]) == ("Pass", "")
    assert default_status(SAMPLE) == ("Not Pass", "เสริมโครงสร้าง")
    assert default_status([]) == ("Pass", "")


def test_info_topic_line_roundtrip():
    from report_ratio import format_info_topic, parse_info_topic
    assert parse_info_topic(format_info_topic("Roof Structure")) == "Roof Structure"
    assert parse_info_topic("#RATIO 1|...") is None


def test_rank_in_batches_solves_chunks_and_rests_between():
    from report_ratio import rank_in_batches
    batches, rests = [], []

    def verify(members):
        batches.append(list(members))
        return [row(m, "LE 50x50x5", m / 10) for m in members]

    rows = rank_in_batches(list(range(1, 6)), verify, chunk=2, pause=0.7,
                           sleep=rests.append, progress=lambda *_: None)
    assert batches == [[1, 2], [3, 4], [5]]
    assert rests == [0.7, 0.7]                      # between batches, not after the last
    assert [r.member for r in rows] == [1, 2, 3, 4, 5]
