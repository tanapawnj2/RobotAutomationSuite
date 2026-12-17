import os

import pytest
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from report_word import display_title


def test_display_title_case_capture():
    assert display_title("1 - Self Weight") == "View - Cases: 1 (Self Weight)"
    assert display_title("5 - Wind X+ 33 m/s (f =1.00) Simulation") == \
        "View - Cases: 5 (Wind X+ 33 m/s (f =1.00) Simulation)"


def test_display_title_renames_combinations():
    assert display_title("Combinations") == "Load Combination"


def test_display_title_keeps_other_titles():
    for t in ("STRUCTURE VIEW", "Strengthening - 1", "Data - Sections", "Member Verification"):
        assert display_title(t) == t


def test_mark_thai_runs(tmp_path):
    import docx
    from docx.oxml.ns import qn
    from report_word import mark_thai_runs
    path = tmp_path / "t.docx"
    d = docx.Document()
    p = d.add_paragraph()
    p.add_run("ผลวิเคราะห์")
    p.add_run("Ratio 1.00")
    d.save(path)
    mark_thai_runs(str(path))
    thai, latin = docx.Document(path).paragraphs[-1].runs
    rpr = thai._r.rPr
    assert rpr.find(qn("w:rFonts")).get(qn("w:hint")) == "cs"
    assert rpr.find(qn("w:cs")) is not None
    assert rpr.find(qn("w:lang")).get(qn("w:bidi")) == "th-TH"
    assert latin._r.rPr is None or latin._r.rPr.find(qn("w:lang")) is None
    children = [c.tag for c in rpr]
    assert children.index(qn("w:rFonts")) < children.index(qn("w:cs")) < children.index(qn("w:lang"))


def test_information_topics_reads_table(tmp_path):
    import docx
    from report_word import information_topics
    path = tmp_path / "info.docx"
    d = docx.Document()
    t = d.add_table(rows=4, cols=4)
    for c, h in enumerate(["No.", "Topic", "Status", "หมายเหตุ"]):
        t.cell(0, c).text = h
    t.cell(1, 1).text = "Purlin Structure"
    t.cell(2, 1).text = "Roof Structure"
    d.save(path)
    assert information_topics(str(path)) == ["Purlin Structure", "Roof Structure"]
    assert information_topics(str(tmp_path / "missing.docx")) == []


def _word_available():
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_build_book_with_empty_organizer_drops_title_page_and_keeps_ratio(tmp_path):
    """Robot exported only its title page (Printout Composition empty): none of it may
    reach the book, and the Ratio table must still be there."""
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src = tmp_path / "robot_only_title_page.docx"
    d = docx.Document()
    d.add_paragraph("OLD ROBOT TITLE PAGE MARKER")
    d.add_paragraph("Project: -15301-C2-CV-02")
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=[],
               rows=[RatioRow(5, 0.61, "C 100x50x5", "STEEL Fe 24", 1.0, 2.0, "12")],
               analysis="a", summary="s")
    text = "\n".join(p.text for p in docx.Document(out).paragraphs)
    cells = " ".join(c.text for t in docx.Document(out).tables for r in t.rows for c in r.cells)
    assert "OLD ROBOT TITLE PAGE MARKER" not in text
    assert "-15301-C2-CV-02" not in text
    assert "Maximum Ratio of Efficiency" in text
    assert "C 100x50x5" in cells


def test_export_adds_new_captures_after_organizer(tmp_path):
    from types import SimpleNamespace as NS
    from report_word import export_robot_report
    calls = []
    org = NS(Count=1, Get=lambda i: NS(TitleText="Member Verification"))
    pe = NS(OrganizerItems=org,
            CreateReportFromOrganizer=lambda: calls.append("organizer"),
            AddScToReport=lambda name: calls.append("sc " + name),
            SaveReportToFile=lambda path, fmt: (calls.append(f"save {fmt}"),
                                                open(path, "wb").write(b"STRUCTURE VIEW 1 - Self Weight")))
    robot = NS(Project=NS(PrintEngine=pe))
    added = export_robot_report(robot, str(tmp_path / "r.rtf"),
                                captures=["STRUCTURE VIEW", "Member Verification", "1 - Self Weight"])
    assert calls == ["organizer", "sc STRUCTURE VIEW", "sc 1 - Self Weight", "save 3"]
    assert added == ["STRUCTURE VIEW", "1 - Self Weight"]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_build_book_puts_captures_appended_after_member_verification_first(tmp_path):
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src = tmp_path / "export.docx"
    d = docx.Document()
    for t in ["OLD TITLE PAGE", "Member Verification", "mv detail text",
              "STRUCTURE VIEW", "sv body", "1 - Self Weight", "case body"]:
        d.add_paragraph(t)
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P",
               item_titles=["Member Verification", "STRUCTURE VIEW", "1 - Self Weight"],
               rows=[RatioRow(5, 0.61, "C 100x50x5", "STEEL Fe 24", 1.0, 2.0, "12")],
               analysis="a", summary="s")
    text = "\n".join(p.text for p in docx.Document(out).paragraphs)
    order = [text.index(k) for k in ("sv body", "case body", "Ratio of Efficiency", "mv detail text")]
    assert order == sorted(order), text
    assert text.count("sv body") == 1 and text.count("case body") == 1, text   # moved, not copied


def test_autoreport_captures_structure_view_then_cases_in_number_order():
    from report_word import autoreport_captures
    names = ["10 - Wind", "my own sketch", "2 - Live", "STRUCTURE VIEW", "1 - Self Weight"]
    assert autoreport_captures(names) == ["STRUCTURE VIEW", "1 - Self Weight", "2 - Live", "10 - Wind"]


def test_required_items_only_what_the_book_still_takes_from_robot():
    from report_word import STANDARD_ITEMS, required_items
    assert required_items(members=True, have_tables=True) == ["Member Verification"]
    assert required_items(members=False, have_tables=True) == []
    assert required_items(members=True, have_tables=False) == STANDARD_ITEMS
    assert "Member Verification" not in required_items(members=False, have_tables=False)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_tables_at_the_end_do_not_pull_the_last_capture_image_along(tmp_path):
    """The last capture's picture is the export's last paragraph; our tables appended
    after it must start their own paragraph (else the page break moves the picture)."""
    import docx
    from PIL import Image
    from report_tables import SectionInfo, sections_table
    from report_word import build_book
    png = tmp_path / "cap.png"
    Image.new("RGB", (40, 20), (200, 0, 0)).save(png)
    src = tmp_path / "export.docx"
    d = docx.Document()
    d.add_paragraph("OLD TITLE PAGE")
    d.add_paragraph("1 - Self Weight")
    d.add_paragraph().add_run().add_picture(str(png))
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["1 - Self Weight"], rows=[],
               analysis="a", summary="s",
               data_tables=[sections_table([SectionInfo("C 100x50x5", [1], 1192, 1, 1, "STEEL")])])
    book = docx.Document(out)
    with_pic = [p for p in book.paragraphs if p._p.xpath(".//pic:pic")]
    assert with_pic, "capture picture missing"
    assert all("Section Properties" not in p.text for p in with_pic)


def test_remove_old_captures_only_autoreport_ones_with_rests():
    from report_word import remove_old_captures

    class Mngr:
        def __init__(self, names):
            self.names = list(names)

        @property
        def Count(self):
            return len(self.names)

        def Get(self, i):
            return self.names[i - 1]

        def Remove(self, name):
            self.names.remove(name)

    m = Mngr(["my sketch", "STRUCTURE VIEW", "1 - Self Weight", "2 - Live"])
    rests = []
    removed = remove_old_captures(m, pause=0.3, sleep=rests.append)
    assert removed == ["STRUCTURE VIEW", "1 - Self Weight", "2 - Live"]
    assert m.names == ["my sketch"]
    assert rests == [0.3] * 3


def test_export_retries_when_robot_dropped_the_captures(tmp_path):
    from types import SimpleNamespace as NS
    from report_word import export_robot_report
    saves, logs = [], []

    def save(path, fmt):
        saves.append(path)
        body = b"Member Verification" + (b" STRUCTURE VIEW" if len(saves) > 1 else b"")
        open(path, "wb").write(body)

    pe = NS(OrganizerItems=NS(Count=1, Get=lambda i: NS(TitleText="Member Verification")),
            ResetReport=lambda: None, CreateReportFromOrganizer=lambda: None,
            AddScToReport=lambda name: None, SaveReportToFile=save)
    robot = NS(Project=NS(PrintEngine=pe))
    added = export_robot_report(robot, str(tmp_path / "r.rtf"), captures=["STRUCTURE VIEW"],
                                sleep=lambda s: None, log=logs.append)
    assert len(saves) == 2 and added == ["STRUCTURE VIEW"]
    assert any("ส่งออกซ้ำ" in m for m in logs)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_no_empty_page_break_paragraph_before_member_verification(tmp_path):
    """The Ratio table inserted in front of the Member Verification heading must not
    leave an empty heading paragraph that breaks the page (= a blank page)."""
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src = tmp_path / "export.docx"
    d = docx.Document()
    for t in ["OLD TITLE PAGE", "Member Verification", "mv detail text"]:
        d.add_paragraph(t)
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"],
               rows=[RatioRow(5, 0.61, "C 100x50x5", "STEEL Fe 24", 1.0, 2.0, "12")],
               analysis="a", summary="s")
    empty_breaks = [p for p in docx.Document(out).paragraphs
                    if not p.text.strip() and p.paragraph_format.page_break_before
                    and not p._p.xpath(".//pic:pic")]
    assert empty_breaks == []


def test_autoreport_captures_merges_recorded_and_listed_names_once():
    from report_word import autoreport_captures
    recorded = ["STRUCTURE VIEW", "1 - Self Weight", "2 - Live"]
    listed = ["1 - Self Weight", "my sketch"]
    assert autoreport_captures(recorded + listed) == ["STRUCTURE VIEW", "1 - Self Weight", "2 - Live"]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_member_verification_one_member_per_page_without_spilled_blank_lines(tmp_path):
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src = tmp_path / "export.docx"
    d = docx.Document()
    for t in ["OLD TITLE PAGE", "Member Verification", "STEEL DESIGN", "member one", "", "", "\t", "",
              "STEEL DESIGN", "member two"]:
        d.add_paragraph(t)
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"],
               rows=[RatioRow(5, 0.61, "C 100x50x5", "STEEL Fe 24", 1.0, 2.0, "12")],
               analysis="a", summary="s")
    paras = docx.Document(out).paragraphs
    steel = [i for i, p in enumerate(paras) if p.text.strip() == "STEEL DESIGN"]
    assert len(steel) == 2
    assert paras[steel[1] - 1].text == "member one"            # blank lines before it removed
    assert paras[steel[1]].paragraph_format.page_break_before
    assert not paras[steel[0]].paragraph_format.page_break_before   # first follows its heading


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_member_verification_keeps_robots_own_page_break_without_adding_another(tmp_path):
    import docx
    from docx.enum.text import WD_BREAK
    from report_ratio import RatioRow
    from report_word import build_book
    src = tmp_path / "export.docx"
    d = docx.Document()
    for t in ["OLD TITLE PAGE", "Member Verification", "STEEL DESIGN", "member one", "", ""]:
        d.add_paragraph(t)
    p = d.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)          # Robot: page break inside the member's first line
    p.add_run("STEEL DESIGN")
    d.add_paragraph("member two")
    d.save(src)
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"],
               rows=[RatioRow(5, 0.61, "C 100x50x5", "STEEL Fe 24", 1.0, 2.0, "12")],
               analysis="a", summary="s")
    paras = docx.Document(out).paragraphs
    second = [p for p in paras if p.text.strip() == "STEEL DESIGN"][1]
    assert not second.paragraph_format.page_break_before      # Robot's break is enough


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_book_is_saved_in_current_word_mode_not_compatibility_mode(tmp_path):
    import docx
    from report_word import build_book
    src = tmp_path / "export.rtf"
    src.write_text(r"{\rtf1\ansi OLD TITLE PAGE\par}", encoding="ascii")
    out = tmp_path / "book.docx"
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=[], rows=[], analysis="a", summary="s")
    settings = docx.Document(out).settings.element
    vals = settings.xpath("//w:compatSetting[@w:name='compatibilityMode']/@w:val")
    assert vals and int(vals[0]) >= 15, vals


def _robot_like_export(path):
    import docx
    d = docx.Document()
    h = d.sections[0].header
    h.paragraphs[0].text = "Robot Structural Analysis Professional 2024  \t"
    for t in ["Author:  Old Author\tFile: M.rtd", "Address:   OLD STREET 1  ",
              ",OLD CITY 10500\tProject: M"]:
        h.add_paragraph(t)
    d.add_paragraph("OLD TITLE PAGE")
    d.add_paragraph("Member Verification")
    d.add_paragraph("STEEL DESIGN")
    d.save(path)


def _header_lines(path):
    import docx
    return [p.text for p in docx.Document(path).sections[0].header.paragraphs]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_author_and_address_in_page_header_can_be_replaced(tmp_path):
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    _robot_like_export(src)
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"], rows=[],
               analysis="a", summary="s",
               author="นายทดสอบ ใจดี", address="99 ถนนใหม่\nกรุงเทพฯ 10110")
    lines = _header_lines(out)
    assert "Author:  นายทดสอบ ใจดี\tFile: M.rtd" in lines
    assert "Address:   99 ถนนใหม่" in lines
    assert "กรุงเทพฯ 10110\tProject: M" in lines
    assert not any("Old Author" in l or "OLD" in l for l in lines)
    import zipfile, re
    with zipfile.ZipFile(out) as z:
        xml = "".join(z.read(n).decode("utf-8") for n in z.namelist() if re.match(r"word/header\d*\.xml", n))
    thai = [r for r in re.findall(r"<w:r[ >].*?</w:r>", xml, flags=re.S)
            if re.search(r"<w:t[^>]*>[^<]*[฀-๿]", r)]
    assert thai and all('w:hint="cs"' in r and "<w:cs/>" in r for r in thai)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_blank_author_and_address_keep_robots_header(tmp_path):
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    _robot_like_export(src)
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"], rows=[],
               analysis="a", summary="s", author="", address="")
    lines = _header_lines(out)
    assert "Author:  Old Author\tFile: M.rtd" in lines
    assert ",OLD CITY 10500\tProject: M" in lines


def test_first_run_has_no_personal_defaults(tmp_path):
    from report_word import load_settings
    assert load_settings(str(tmp_path / "settings.json")) == {
        "author": "", "address": "", "cover_author": "",
        "cover_title": "ROOF STRUCTURE CALCULATION", "setup_done": False}


def test_settings_are_saved_and_header_memory_keeps_the_rest(tmp_path):
    from report_word import load_settings, save_settings, load_header_fields, save_header_fields
    p = str(tmp_path / "settings.json")
    save_settings(p, author="นายทดสอบ", address="99 ถนนใหม่\nกรุงเทพฯ", cover_author="ABC CO., LTD.",
                  cover_title="STEEL ROOF CALCULATION", setup_done=True)
    save_header_fields(p, "คนใหม่", "ที่อยู่ใหม่")          # the AUTOREPORT panel remembers the header
    s = load_settings(p)
    assert (s["author"], s["address"]) == ("คนใหม่", "ที่อยู่ใหม่")
    assert (s["cover_author"], s["cover_title"], s["setup_done"]) == \
        ("ABC CO., LTD.", "STEEL ROOF CALCULATION", True)
    assert load_header_fields(p) == ("คนใหม่", "ที่อยู่ใหม่")


def test_old_header_file_keeps_its_values_but_still_asks_for_setup(tmp_path):
    from report_word import load_settings
    p = tmp_path / "settings.json"
    p.write_text('{"author": "A", "address": "B"}', encoding="utf-8")
    s = load_settings(str(p))
    assert (s["author"], s["address"], s["setup_done"]) == ("A", "B", False)


def test_broken_settings_file_gives_the_defaults(tmp_path):
    from report_word import load_settings
    p = tmp_path / "settings.json"
    p.write_text("not json", encoding="utf-8")
    assert load_settings(str(p))["setup_done"] is False


def test_no_personal_details_are_built_in():
    import report_word
    src = open(report_word.__file__, encoding="utf-8").read()
    assert report_word.COVER_AUTHOR == ""
    assert "Tanapawn" not in src and "SAMYAN" not in src and "SITRON" not in src


def test_cover_title_default_is_roof_structure():
    from report_word import COVER_TITLE
    assert COVER_TITLE == "ROOF STRUCTURE CALCULATION"


def _cover_lines(tmp_path, title):
    import docx
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    _robot_like_export(src)
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title=title, project="PRJ", item_titles=["Member Verification"], rows=[],
               analysis="a", summary="s")
    paras = docx.Document(out).paragraphs
    end = next(i for i, p in enumerate(paras) if p.text.startswith("Project: PRJ"))
    return [p.text for p in paras[:end + 1] if p.text.strip()]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_cover_shows_the_typed_title(tmp_path):
    assert _cover_lines(tmp_path, "ROOF STRUCTURE CALCULATION") == \
        ["STRUCTURE ANALYSIS", "ROOF STRUCTURE CALCULATION", "Project: PRJ"]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_cover_without_title_when_left_out(tmp_path):
    assert _cover_lines(tmp_path, "") == ["STRUCTURE ANALYSIS", "Project: PRJ"]


def _cover_author_lines(tmp_path, **kw):
    import docx
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    _robot_like_export(src)
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="PRJ", item_titles=["Member Verification"], rows=[],
               analysis="a", summary="s", **kw)
    paras = docx.Document(out).paragraphs
    end = next(i for i, p in enumerate(paras) if p.text.strip() == "Design Criteria")
    return [p.text for p in paras[:end] if p.text.startswith("Author")]


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_cover_author_line_is_dropped_when_none_is_set(tmp_path):
    assert _cover_author_lines(tmp_path) == []          # each user sets their own in ตั้งค่า


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_cover_author_can_be_changed_or_left_out(tmp_path):
    assert _cover_author_lines(tmp_path, cover_author="บริษัท ทดสอบ จำกัด") == ["Author: บริษัท ทดสอบ จำกัด"]
    assert _cover_author_lines(tmp_path, cover_author="") == []


def _mv_export(path, members):
    import docx
    d = docx.Document()
    d.add_paragraph("OLD TITLE PAGE")
    d.add_paragraph("Member Verification")
    for m in members:
        d.add_paragraph("STEEL DESIGN")
        d.add_paragraph(f"MEMBER:  {m}  POINT:  3  COORDINATE:  x = 0.00 L")
        d.add_paragraph(f"body of {m}")
        d.add_paragraph("")
    d.save(path)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_steel_design_pages_follow_the_ratio_table_order(tmp_path):
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    _mv_export(src, [13, 999, 126, 63])          # Robot's order, plus a member not in the table
    rows = [RatioRow(m, r, "S", "STEEL Fe 24", 1.0, 1.0, "11") for m, r in
            ((63, 0.15), (13, 0.12), (126, 0.11), (101, 0.03))]
    logged = []
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["Member Verification"], rows=rows,
               analysis="a", summary="s", log=logged.append)
    paras = docx.Document(out).paragraphs
    bodies = [p.text for p in paras if p.text.startswith("body of ")]
    assert bodies == ["body of 63", "body of 13", "body of 126"]
    steel = [p for p in paras if p.text.strip() == "STEEL DESIGN"]
    assert not steel[0].paragraph_format.page_break_before
    assert all(p.paragraph_format.page_break_before for p in steel[1:])
    assert any("101" in m and "WARNING" in m for m in logged)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_warns_when_export_has_no_member_verification(tmp_path):
    import docx
    from report_ratio import RatioRow
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    d = docx.Document(); d.add_paragraph("OLD TITLE PAGE"); d.add_paragraph("STRUCTURE VIEW"); d.save(src)
    logged = []
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["STRUCTURE VIEW"],
               rows=[RatioRow(70, 0.15, "S", "STEEL Fe 24", 1.0, 1.0, "11")],
               analysis="a", summary="s", log=logged.append)
    assert any("WARNING" in m and "Member Verification" in m for m in logged)


@pytest.mark.skipif(not _word_available(), reason="needs Word")
def test_no_marlett_boxes_left_from_robot_export(tmp_path):
    """Robot puts its pictures in Marlett paragraphs with a trailing space, which
    Marlett draws as an empty box next to every capture."""
    import docx
    import zipfile
    from report_word import build_book
    src, out = tmp_path / "export.docx", tmp_path / "book.docx"
    d = docx.Document()
    d.add_paragraph("OLD TITLE PAGE")
    d.add_paragraph("STRUCTURE VIEW")
    p = d.add_paragraph()
    r = p.add_run(" ")
    r.font.name = "Marlett"
    d.save(src)
    here = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    build_book(str(src), str(out), template_docx=os.path.join(here, "report_template.docx"),
               title="T", project="P", item_titles=["STRUCTURE VIEW"], rows=[],
               analysis="a", summary="s")
    with zipfile.ZipFile(out) as z:
        assert "Marlett" not in z.read("word/document.xml").decode("utf-8")
