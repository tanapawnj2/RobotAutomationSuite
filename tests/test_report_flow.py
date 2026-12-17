import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from report_word import output_path

STEM = "PRJ001-01 STRUCTURE CAL (Carport type 01)_16122026"


def test_output_path_is_model_name_and_cover_title(tmp_path):
    rtd = tmp_path / f"{STEM}.rtd"
    assert output_path(str(rtd), "P", "ROOF STRUCTURE CALCULATION") == \
        str(tmp_path / f"{STEM} - ROOF STRUCTURE CALCULATION.docx")


def test_output_path_without_cover_title(tmp_path):
    rtd = tmp_path / "A18.rtd"
    assert output_path(str(rtd), "A18", "") == str(tmp_path / "A18 - รายการคำนวณ.docx")


def test_output_path_unsaved():
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    assert output_path("", "SAMPLE B2", "ROOF") == os.path.join(docs, "SAMPLE B2 - ROOF.docx")


def test_output_path_never_overwrites(tmp_path):
    rtd = tmp_path / "A18.rtd"
    (tmp_path / "A18 - ROOF.docx").write_bytes(b"x")
    (tmp_path / "A18 - ROOF (2).docx").write_bytes(b"x")
    assert output_path(str(rtd), "A18", "ROOF") == str(tmp_path / "A18 - ROOF (3).docx")


def test_output_path_drops_characters_windows_cannot_use(tmp_path):
    rtd = tmp_path / "A18.rtd"
    assert output_path(str(rtd), "A18", 'ROOF / CANOPY: "B"?') == str(tmp_path / "A18 - ROOF - CANOPY- -B-.docx")
