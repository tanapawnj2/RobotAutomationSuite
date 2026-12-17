"""Word side of AUTOREPORT: the cover/criteria template and assembling the book.
Every Word call runs in a private hidden instance (DispatchEx) so documents the
user has open are never touched."""
import os
import re
import shutil
import tempfile
from contextlib import contextmanager

WD_FORMAT_DOCX = 16
COVER_TITLE = "ROOF STRUCTURE CALCULATION"           # default in the AUTOREPORT panel
COVER_AUTHOR = ""             # cover "Author:" line; each user sets theirs in ตั้งค่า (settings file)
REFERENCE_COVER_TITLE = "INVERTER STATION STRUCTURE CALCULATION"   # title line of the reference book
CRITERIA_END = "7. Load Combination"


def output_path(rtd_path: str, project_name: str, title: str) -> str:
    """'<model name> - <cover title>.docx' next to the model (Documents when the model
    was never saved); 'รายการคำนวณ' when the cover has no title. Adds ' (2)',
    ' (3)'... instead of overwriting an existing file."""
    import re
    if rtd_path:
        folder = os.path.dirname(os.path.abspath(rtd_path))
        stem = os.path.splitext(os.path.basename(rtd_path))[0]
    else:
        folder = os.path.join(os.path.expanduser("~"), "Documents")
        stem = project_name or "Robot"
    name = re.sub(r"-{2,}", "-", re.sub(r'[<>:"/\\|?*\x00-\x1f]', "-", title or "")).strip(" .")
    base = os.path.join(folder, f"{stem} - {name or 'รายการคำนวณ'}")
    path, n = base + ".docx", 2
    while os.path.exists(path):
        path, n = f"{base} ({n}).docx", n + 1
    return path


_RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
              "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden",
              "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
              "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
              "specVanish", "oMath"]


def _is_thai(text: str) -> bool:
    return any("฀" <= ch <= "๿" for ch in text)


def mark_thai_runs(docx_path: str) -> None:
    """Make every run with Thai text look typed in Word: rFonts hint=cs, w:cs,
    w:lang bidi=th-TH, and the complex-script twins of b/i/sz (schema order kept)."""
    import docx
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    def child(rpr, name, create=True):
        el = rpr.find(qn("w:" + name))
        if el is None and create:
            el = OxmlElement("w:" + name)
            pos = _RPR_ORDER.index(name)
            after = [c for c in rpr if c.tag.split("}")[1] in _RPR_ORDER
                     and _RPR_ORDER.index(c.tag.split("}")[1]) < pos]
            if after:
                after[-1].addnext(el)
            else:
                rpr.insert(0, el)
        return el

    d = docx.Document(docx_path)
    changed = False
    for r in d.element.body.iter(qn("w:r")):
        text = "".join(t.text or "" for t in r.iter(qn("w:t")))
        if not _is_thai(text):
            continue
        rpr = r.get_or_add_rPr()
        child(rpr, "rFonts").set(qn("w:hint"), "cs")
        for latin, cs in (("b", "bCs"), ("i", "iCs")):
            if rpr.find(qn("w:" + latin)) is not None:
                child(rpr, cs)
        sz = rpr.find(qn("w:sz"))
        if sz is not None:
            child(rpr, "szCs").set(qn("w:val"), sz.get(qn("w:val")))
        child(rpr, "cs")
        child(rpr, "lang").set(qn("w:bidi"), "th-TH")
        changed = True
    if changed:
        d.save(docx_path)


@contextmanager
def word_app():
    import win32com.client
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        yield word
    finally:
        word.Quit(0)


def _replace_paragraph_text(doc, startswith: str, new_text: str) -> bool:
    for p in doc.Paragraphs:
        rng = p.Range
        text = rng.Text.rstrip("\r\x07")
        if text.strip().startswith(startswith):
            rng.MoveEnd(1, -1)            # keep the paragraph mark (and its formatting)
            rng.Text = new_text
            return True
    return False


def make_template(source_docx: str, out_docx: str) -> None:
    """Cover + Design Criteria 1-6 of a reference book, with {TITLE}/{PROJECT}
    placeholders. Works on a temp copy: the source file is never opened for writing."""
    tmp = os.path.join(tempfile.mkdtemp(), "source.docx")
    shutil.copy2(source_docx, tmp)
    with word_app() as word:
        doc = word.Documents.Open(tmp, AddToRecentFiles=False)
        try:
            cut = None
            for p in doc.Paragraphs:
                if p.Range.Text.strip().startswith(CRITERIA_END):
                    cut = p.Range.Start
                    break
            if cut is None:
                raise ValueError(f"'{CRITERIA_END}' not found in {source_docx}")
            doc.Range(cut, doc.Content.End).Delete()
            while doc.Paragraphs.Count > 1 and not doc.Paragraphs.Last.Range.Text.strip():
                last = doc.Paragraphs.Last.Range
                prev_end = doc.Paragraphs(doc.Paragraphs.Count - 1).Range.End
                doc.Range(prev_end - 1, last.End - 1).Delete()
                if doc.Paragraphs.Last.Range.Text.strip() or doc.Paragraphs.Last.Range.End == last.End:
                    break
            if not _replace_paragraph_text(doc, REFERENCE_COVER_TITLE, "{TITLE}"):
                raise ValueError("cover title line not found")
            if not _replace_paragraph_text(doc, "Project:", "Project: {PROJECT}"):
                raise ValueError("cover project line not found")
            doc.SaveAs2(os.path.abspath(out_docx), WD_FORMAT_DOCX)
        finally:
            doc.Close(0)


INFORMATION_HEADING = "INFORMATION"
CRITERIA_HEADING = "Design Criteria"


INFORMATION_TOPICS = ["Purlin Structure", "Roof Structure", "", "", ""]
INFORMATION_NOTES = [
    "การประเมินเพื่อวิเคราะห์ความแข็งแรงของโครงสร้างหลังคา โดยพิจารณาเฉพาะส่วนของโครงสร้าง"
    "หลังคาซึ่งประกอบไปด้วย แป โครงถัก จันทัน เท่านั้น ซึ่งถือว่าโครงสร้างส่วนอื่น เช่น เสา ฐานราก "
    "มีความมั่นคงแข็งแรง เพียงพอ",
    "ในการวิเคราะห์ถือว่าโครงสร้างเดิมมีความสมบูรณ์มิได้พิจารณาผลจากความชำรุดเสียหาย ดังนั้น "
    "เจ้าของโครงการควรแก้ไขความเสียหายที่พบและปรับปรุงให้อยู่ในสภาพที่สมบูรณ์ก่อนที่จะดำเนินการ",
    "การวิเคราะห์มิได้พิจารณาแรงที่เป็นผลมาจากแผ่นดินไหว",
    "การวิเคราะห์มิได้พิจารณาผลจากภัยพิบัติทางธรรมชาติ เช่น ลมพายุ เป็นต้น",
    "รายการคำนวณนี้จัดทำตามข้อมูลแบบที่ได้รับ ยังไม่ได้สำรวจหน้างานจริงโดยละเอียด ดังนั้น "
    "ผลการประเมินอาจมีการเปลี่ยนแปลง หากแบบไม่สอดคล้องกับโครงสร้างหน้างานจริง",
]


INFO_HEADERS = ["No.", "Topic", "Status", "หมายเหตุ"]


def information_topics(docx_path: str) -> list[str]:
    """Non-empty Topic cells of the INFORMATION table ([] when the file is missing)."""
    if not os.path.isfile(docx_path):
        return []
    import docx
    for table in docx.Document(docx_path).tables:
        if [c.text.strip() for c in table.rows[0].cells] == INFO_HEADERS:
            return [t for r in table.rows[1:] if (t := r.cells[1].text.strip())]
    return []


def make_information_page(out_docx: str) -> None:
    """The optional INFORMATION page of inspection-report books (topic table + notes),
    as real, editable Word text. The user edits topics/notes in this file per project."""
    from report_tables import TableSpec
    with word_app() as word:
        doc = word.Documents.Add()
        try:
            spec = TableSpec(INFORMATION_HEADING, ["No.", "Topic", "Status", "หมายเหตุ"],
                             [[str(i) if t else "", t, "", ""] for i, t in enumerate(INFORMATION_TOPICS, 1)],
                             ["c", "c", "c", "c"], [10, 44, 23, 23])
            _insert_table_spec(doc, 0, spec, page_break=True)
            start = doc.Content.End - 1
            doc.Range(start, start).InsertAfter("หมายเหตุ\r")
            title = doc.Range(start, start + len("หมายเหตุ"))
            title.Font.Bold = title.Font.BoldBi = True
            title.Font.Underline = 1
            for note in INFORMATION_NOTES:
                s = doc.Content.End - 1
                doc.Range(s, s).InsertAfter(note + "\r")
                doc.Range(s, doc.Content.End - 1).ListFormat.ApplyNumberDefault()
            body = doc.Range(start, doc.Content.End)
            body.Font.Name = body.Font.NameBi = THAI_FONT
            body.Font.Size = body.Font.SizeBi = 16
            doc.SaveAs2(os.path.abspath(out_docx), WD_FORMAT_DOCX)
        finally:
            doc.Close(0)


# ---- Robot report export --------------------------------------------------------

STANDARD_ITEMS = [
    "Data - Sections",
    "Data - Materials",
    "Loads - Cases",
    "Combinations",
    "Reactions ULS: global extremes",
    "Displacements SLS: global extremes",
    "Member Verification",
]
I_OFF_RTF_JPEG = 3


def organizer_titles(robot) -> list[str]:
    org = robot.Project.PrintEngine.OrganizerItems
    return [org.Get(i).TitleText for i in range(1, org.Count + 1)]


def missing_standard_items(robot, required: list[str] | None = None) -> list[str]:
    have = set(organizer_titles(robot))
    return [t for t in (STANDARD_ITEMS if required is None else required) if t not in have]


def required_items(members: bool, have_tables: bool) -> list[str]:
    """Organizer items the book still takes from Robot: its data tables only when ours
    could not be read, Member Verification only when members were chosen."""
    return [t for t in STANDARD_ITEMS
            if (t == "Member Verification" and members) or (t != "Member Verification" and not have_tables)]


def remove_old_captures(mngr, pause: float = 0.3, sleep=None) -> list[str]:
    """Delete this tool's captures from an earlier run (STRUCTURE VIEW, 'N - case'),
    one at a time with a short rest; the user's other captures stay."""
    import time
    rest = sleep or time.sleep
    old = autoreport_captures([mngr.Get(i) for i in range(1, mngr.Count + 1)])
    for name in old:
        mngr.Remove(name)
        rest(pause)
    return old


def autoreport_captures(names: list[str]) -> list[str]:
    """This tool's screen captures among `names`: STRUCTURE VIEW, then 'N - case' by N."""
    names = list(dict.fromkeys(names))          # recorded + listed may overlap
    cases = sorted((n for n in names if re.match(r"^\d+ - ", n)), key=lambda n: int(n.split(" - ", 1)[0]))
    return ([STRUCTURE_VIEW] if STRUCTURE_VIEW in names else []) + cases


def _missing_in_file(path: str, names: list[str]) -> list[str]:
    """ASCII capture titles not found in the exported file (non-ASCII titles are
    escaped inside RTF, so they cannot be checked this way and are skipped)."""
    data = open(path, "rb").read()
    return [n for n in names if n.isascii() and n.encode() not in data]


def export_robot_report(robot, rtf_path: str, captures=(), sleep=None, log=print) -> list[str]:
    """Everything in Printout Composition, then the given screen captures that are not
    in it yet (the API cannot put captures into Printout Composition itself), exported
    by Robot. Member Verification prints the latest RDim Solve. Returns the captures
    that were added (they come after the organizer items in the file).
    Robot once exported without the added captures; the file is checked and the
    export repeated once after a rest when that happens."""
    import time
    rest = sleep or time.sleep
    pe = robot.Project.PrintEngine
    have = set(organizer_titles(robot))
    added = [c for c in captures if c not in have]
    path = os.path.abspath(rtf_path)
    for attempt in (1, 2):
        if attempt == 2:
            log(f"  ภาพ {len(missing)} ภาพไม่อยู่ในไฟล์ที่ส่งออก ({', '.join(missing[:3])}...) — พักแล้วส่งออกซ้ำ")
            rest(3)
            pe.ResetReport()
        pe.CreateReportFromOrganizer()
        for name in added:
            pe.AddScToReport(name)
        pe.SaveReportToFile(path, I_OFF_RTF_JPEG)
        missing = _missing_in_file(path, added)
        if not missing:
            break
    else:
        log(f"WARNING: ส่งออกซ้ำแล้วยังไม่มีภาพ: {', '.join(missing)}")
    return added


# ---- book assembly --------------------------------------------------------------

WD_STYLE_HEADING_1 = -2
WD_THAI = 1054                         # wdThai
WD_CURRENT_MODE = 15                  # wdWord2013: current Word file format behaviour
WD_COLOR_RED = 255
WD_SEPARATE_BY_TABS = 1
WD_HEADER_FIRST_PAGE = 2
THAI_FONT = "TH Sarabun New"
RATIO_HEADING = "Maximum Ratio of Efficiency"
ANALYSIS_HEADING = "ผลวิเคราะห์โครงสร้าง"
SUMMARY_HEADING = "สรุปผลวิเคราะห์โครงสร้าง"
STRUCTURE_VIEW = "STRUCTURE VIEW"
BREAK_BEFORE = {"Data - Sections", "Combinations", "Reactions ULS: global extremes", "Member Verification"}


def _para_text(p) -> str:
    return p.Range.Text.replace("\x07", "").strip()


WD_WITHIN_TABLE = 12


def _title_paragraphs(doc, titles: set) -> list:
    """(paragraph, text) of every paragraph whose whole text is an item title. Table
    cells are skipped: the Combinations table has a cell that reads 'Combinations'."""
    return [(p, t) for p in doc.Paragraphs
            if (t := _para_text(p)) in titles and not p.Range.Information(WD_WITHIN_TABLE)]


def display_title(title: str) -> str:
    """Robot capture name -> the title used in the reference books."""
    import re
    if title == "Combinations":
        return "Load Combination"
    m = re.match(r"^(\d+) - (.+)$", title)
    return f"View - Cases: {m.group(1)} ({m.group(2)})" if m else title


def _make_heading(rng, page_break: bool) -> None:
    rng.Style = rng.Document.Styles(WD_STYLE_HEADING_1)
    rng.Font.Color = WD_COLOR_RED
    rng.ParagraphFormat.PageBreakBefore = page_break


def _usable(doc):
    ps = doc.Sections(1).PageSetup
    return ps.PageWidth - ps.LeftMargin - ps.RightMargin, ps.PageHeight - ps.TopMargin - ps.BottomMargin


def _fit(shape, max_w: float, max_h: float) -> None:
    if shape.Width <= 0 or shape.Height <= 0:
        return
    scale = min(max_w / shape.Width, max_h / shape.Height)
    shape.LockAspectRatio = True
    shape.Width = shape.Width * scale


def _thai_paragraphs(rng, text: str) -> None:
    """One tab-prefixed paragraph per line, TH Sarabun New 16 (Latin and complex script)."""
    for line in text.splitlines() or [""]:
        start = rng.Document.Content.End - 1
        rng.Document.Range(start, start).InsertAfter("\t" + line + "\r")
        para = rng.Document.Range(start, rng.Document.Content.End - 1)
        para.Style = rng.Document.Styles(-1)          # wdStyleNormal
        f = para.Font
        f.Name = THAI_FONT
        f.NameBi = THAI_FONT
        f.Size = 16
        f.SizeBi = 16
        f.Color = 0


def _rgb(r: int, g: int, b: int) -> int:
    return r + g * 256 + b * 65536


TABLE_HEADER_FILL = _rgb(31, 78, 121)
TABLE_BAND_FILL = _rgb(234, 241, 248)
TABLE_BORDER = _rgb(191, 191, 191)
TABLE_FONT_SIZE = 14
NOTE_COLOR = _rgb(89, 89, 89)
ALIGN = {"l": 0, "c": 1, "r": 2}
SUPERSCRIPTS = {"²": "2", "³": "3", "⁴": "4"}
DATA_TITLES = STANDARD_ITEMS[:6]          # Robot tables replaced by our own
TABLE_PAGE_BREAK = {"Section Properties", "Load Combinations", "Reactions ULS: global extremes"}


def _insert_table_spec(doc, pos: int, spec, page_break: bool) -> int:
    """Heading (+ note) + styled table at `pos`; returns the position right after it."""
    clean = lambda s: str(s).replace("\t", " ").replace("\r", " ").replace("\n", " ")
    head = spec.title + "\r"
    note = (clean(spec.note) + "\r") if spec.note else ""
    lines = ["\t".join(clean(c) for c in spec.headers)] + ["\t".join(clean(c) for c in row) for row in spec.rows]
    body = "\r".join(lines) + "\r"
    doc.Range(pos, pos).InsertBefore(head + note + body + "\r")
    _make_heading(doc.Range(pos, pos + len(spec.title)), page_break)
    at = pos + len(head)
    if note:
        nr = doc.Range(at, at + len(note) - 1)
        nr.Style = doc.Styles(-1)
        nr.Font.Size, nr.Font.Italic, nr.Font.Color = 11, True, NOTE_COLOR
        at += len(note)
    trng = doc.Range(at, at + len(body) - 1)
    trng.Style = doc.Styles(-1)
    table = trng.ConvertToTable(WD_SEPARATE_BY_TABS, len(lines), len(spec.headers))
    _style_table(table, spec)
    return table.Range.End + 1


def _style_table(table, spec) -> None:
    rng = table.Range
    f = rng.Font
    f.Name = f.NameBi = THAI_FONT
    f.Size = f.SizeBi = TABLE_FONT_SIZE
    f.Color = 0
    pf = rng.ParagraphFormat
    pf.SpaceBefore = pf.SpaceAfter = 0
    pf.LineSpacingRule = 0                       # single
    rng.Cells.VerticalAlignment = 1              # center
    table.TopPadding = table.BottomPadding = 1
    for b in (-1, -2, -3, -4, -5, -6):           # top, left, bottom, right, inside H/V
        border = table.Borders(b)
        border.LineStyle = 1
        border.LineWidth = 4                     # 1/2 pt
        border.Color = TABLE_BORDER
    table.AllowAutoFit = False
    table.PreferredWidthType = 2                 # percent
    table.PreferredWidth = 100
    for col, pct in zip(table.Columns, spec.widths):
        col.PreferredWidthType = 2
        col.PreferredWidth = pct
    header = table.Rows(1)
    header.HeadingFormat = True
    header.Shading.BackgroundPatternColor = TABLE_HEADER_FILL
    header.Range.Font.Color = _rgb(255, 255, 255)
    header.Range.Font.Bold = header.Range.Font.BoldBi = True
    header.Range.ParagraphFormat.Alignment = ALIGN["c"]
    # mm² / mm⁴: TH Sarabun New has no ⁴, so write the digit and make it a real superscript
    doc = table.Range.Document
    for c in range(1, table.Columns.Count + 1):
        cell = table.Cell(1, c).Range
        for idx, ch in enumerate(cell.Text):
            if ch in SUPERSCRIPTS:
                char = doc.Range(cell.Start + idx, cell.Start + idx + 1)
                char.Text = SUPERSCRIPTS[ch]
                doc.Range(cell.Start + idx, cell.Start + idx + 1).Font.Superscript = True
    for r_idx, c_idx in spec.danger_cells:
        cr = table.Cell(r_idx + 2, c_idx + 1).Range
        cr.Font.Color = WD_COLOR_RED
        cr.Font.Bold = cr.Font.BoldBi = True
    for r in range(2, table.Rows.Count + 1):
        row = table.Rows(r)
        if r % 2 == 1:
            row.Shading.BackgroundPatternColor = TABLE_BAND_FILL
        first = row.Cells(1).Range.Text.strip("\r\x07 ")
        if first in ("MAX", "MIN"):
            row.Range.Font.Bold = row.Range.Font.BoldBi = True
        for c, a in enumerate(spec.align, 1):
            table.Cell(r, c).Range.ParagraphFormat.Alignment = ALIGN[a]


def _captures_first(doc, titles: set, capture_titles: set) -> None:
    """Captures added at export time come after the organizer items (tables, Member
    Verification): move every capture block that follows a non-capture block up in
    front of the first non-capture block, keeping their order."""
    found = _title_paragraphs(doc, titles)
    first_other = next((p.Range.Start for p, t in found if t not in capture_titles), None)
    if first_other is None:
        return
    late = []
    for idx, (p, t) in enumerate(found):
        if t in capture_titles and p.Range.Start > first_other:
            end = found[idx + 1][0].Range.Start if idx + 1 < len(found) else doc.Content.End - 1
            late.append((p.Range.Start, end))
    if not late:
        return
    # copy them (in order) to the front of the tables, then delete the originals
    at = first_other
    pieces = [doc.Range(a, b).FormattedText for a, b in late]
    shift = 0
    for piece in pieces:
        rng = doc.Range(at, at)
        rng.FormattedText = piece
        if not rng.Text.endswith("\r"):          # the document's last block has no own mark
            rng.InsertParagraphAfter()
        at = rng.End
        shift += rng.End - rng.Start
    for a, b in reversed(late):
        doc.Range(a + shift, b + shift).Delete()


def _replace_after_label(story, label: str, stop: str, value: str, span: int = 0) -> None:
    """In a header story, replace the text after `label` (keeping its spaces) up to
    `stop` (a tab field such as '\\tFile:') when it lies within `span` more
    paragraphs, else to the end of the label's paragraph."""
    text = story.Text
    i = text.find(label)
    if i < 0:
        return
    j = i + len(label)
    while j < len(text) and text[j] == " ":
        j += 1
    para_end = text.find("\r", j)
    para_end = len(text) if para_end < 0 else para_end
    k = text.find(stop, j)
    end = k if k >= 0 and text.count("\r", j, k) <= span else para_end
    part = story.Duplicate
    part.SetRange(story.Start + j, story.Start + end)
    part.Text = value
    part.Font.NameBi = THAI_FONT
    part.LanguageIDOther = WD_THAI


# Per-user defaults, set on first launch ("ตั้งค่าเริ่มต้น") and changeable from the
# launcher's ตั้งค่า button. Kept next to the program; nothing personal is built in.
SETTINGS_FILE = HEADER_FIELDS_FILE = "autoreport_header.json"
SETTING_DEFAULTS = {"author": "", "address": "", "cover_author": COVER_AUTHOR, "cover_title": COVER_TITLE}


def _read_settings_file(path) -> dict:
    import json
    try:
        with open(path, encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def load_settings(path: str) -> dict:
    """author, address (page header), cover_author, cover_title and setup_done
    (False until the user has saved the first-launch settings)."""
    data = _read_settings_file(path)
    out = {k: str(data.get(k, v)) for k, v in SETTING_DEFAULTS.items()}
    out["setup_done"] = bool(data.get("setup_done", False))
    return out


def save_settings(path: str, **values) -> None:
    """Update only the given keys, keeping the rest of the file."""
    import json
    data = _read_settings_file(path)
    data.update(values)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)


def load_header_fields(path: str) -> tuple[str, str]:
    """(author, address) for the page header; blanks keep Robot's own header text."""
    s = load_settings(path)
    return s["author"], s["address"]


def save_header_fields(path: str, author: str, address: str) -> None:
    save_settings(path, author=author, address=address)


def _set_header_fields(doc, author: str = "", address: str = "") -> None:
    """Author / Address lines Robot writes into the page header; blank keeps Robot's."""
    if not (author or address):
        return
    for sec in doc.Sections:
        for kind in (1, 2, 3):                 # primary, first page, even pages
            hdr = sec.Headers(kind)
            if not hdr.Exists or (sec.Index > 1 and hdr.LinkToPrevious):
                continue
            if author:
                _replace_after_label(hdr.Range, "Author:", "\tFile:", author.strip())
            if address:
                lines = [l.strip() for l in address.strip().splitlines() if l.strip()]
                _replace_after_label(hdr.Range, "Address:", "\tProject:", "\r".join(lines), span=1)


MV_MEMBER_START = "STEEL DESIGN"


MV_MISSING = ("WARNING: ไฟล์ที่ส่งออกจาก Robot ไม่มี Member Verification — เล่มนี้จะไม่มีหน้า STEEL DESIGN\n"
              "  เพิ่มใน Robot: Printout Composition > แท็บ Standard > Member Verification > Add > > Close > เซฟโมเดล แล้วรัน AUTOREPORT ใหม่")


def _order_members(doc, members: list[int], log=print) -> None:
    """Member Verification (STEEL DESIGN pages) in the order of the Ratio table.
    Pages of members not in the table are dropped; table members Robot did not
    print are reported, so a stale or missing printout never goes unnoticed."""
    if not members:
        return
    paras = list(doc.Paragraphs)
    mv = next((i for i, p in enumerate(paras) if _para_text(p) == "Member Verification"), None)
    starts = [] if mv is None else \
        [i for i in range(mv + 1, len(paras)) if _para_text(paras[i]) == MV_MEMBER_START]
    if not starts:
        log(MV_MISSING)
        return
    nxt = next((i for i in range(starts[-1] + 1, len(paras)) if paras[i].OutlineLevel == 1), None)
    region_end = paras[nxt].Range.Start if nxt is not None else _fresh_end_paragraph(doc)
    paras = list(doc.Paragraphs)               # _fresh_end_paragraph may have added one
    blocks, printed = {}, []
    for n, i in enumerate(starts):
        end = paras[starts[n + 1]].Range.Start if n + 1 < len(starts) else region_end
        rng = doc.Range(paras[i].Range.Start, end)
        m = re.search(r"MEMBER:\s*(\d+)", rng.Text)
        if m:
            printed.append(int(m.group(1)))
            blocks.setdefault(int(m.group(1)), rng)
    order = [m for m in members if m in blocks]
    missing = [m for m in members if m not in blocks]
    if missing:
        log(f"WARNING: Robot ไม่ได้พิมพ์ STEEL DESIGN ของ member {', '.join(map(str, missing))} "
            f"(พิมพ์มา: {', '.join(map(str, printed)) or '-'}) — หน้าของ member นี้จะไม่มีในเล่ม")
    if order == printed:
        return
    region_start = paras[starts[0]].Range.Start
    tail = doc.Range(region_end, region_end)
    for m in order:
        tail.FormattedText = blocks[m].FormattedText
        tail.Collapse(0)                       # wdCollapseEnd
    doc.Range(region_start, region_end).Delete()


SYMBOL_FONTS = ("Marlett",)


def _drop_symbol_fonts(doc) -> None:
    """Robot writes the paragraphs holding its pictures in Marlett with a trailing
    space; Marlett draws that space as an empty box beside every capture. Give that
    text an ordinary font (the pictures are unaffected)."""
    for name in SYMBOL_FONTS:
        for latin in (True, False):            # Latin-script name, then complex-script name
            f = doc.Content.Find
            f.ClearFormatting()
            f.Replacement.ClearFormatting()
            if latin:
                f.Font.Name = name
                f.Replacement.Font.Name = "Times New Roman"
            else:
                f.Font.NameBi = name
                f.Replacement.Font.NameBi = "Times New Roman"
            # FindText, MatchCase, WholeWord, Wildcards, SoundsLike, AllForms, Forward,
            # Wrap(wdFindContinue), Format, ReplaceWith, Replace(wdReplaceAll)
            f.Execute("", False, False, False, False, False, True, 1, True, "", 2)
        for p in doc.Paragraphs:               # paragraph marks the search can miss
            fnt = p.Range.Characters.Last.Font
            if fnt.Name == name:
                fnt.Name = "Times New Roman"
            if fnt.NameBi == name:
                fnt.NameBi = "Times New Roman"


def _member_per_page(doc) -> None:
    """Member Verification: Robot pads each member with blank lines and keeps the next
    member together; with our heading on the first page those blank lines spill onto
    a page of their own. Drop the blank lines before each member and start every
    member after the first on a new page."""
    paras = list(doc.Paragraphs)
    mv = next((i for i, p in enumerate(paras) if _para_text(p) == "Member Verification"), None)
    if mv is None:
        return
    starts = [i for i in range(mv + 1, len(paras)) if _para_text(paras[i]) == MV_MEMBER_START]
    for n, i in reversed(list(enumerate(starts))):
        if n and not paras[i].Range.Text.startswith("\x0c"):   # Robot's own break is enough
            paras[i].Format.PageBreakBefore = True
        if not n and paras[i].Range.Text.startswith("\x0c"):   # first member stays under the heading
            paras[i].Range.Characters(1).Delete()
        j = i - 1
        blanks = []
        while j > mv and not paras[j].Range.Text.strip("\r\t \x0c") \
                and paras[j].Range.InlineShapes.Count == 0 and not paras[j].Range.Information(12):
            blanks.append(paras[j])
            j -= 1
        for p in blanks:                      # already bottom-up
            p.Range.Delete()


def _drop_empty_page_breaks(doc) -> None:
    """Empty paragraphs that break the page (left over when a block is inserted in
    front of a heading and the split part keeps its 'page break before') would print
    a blank page: delete them."""
    for p in reversed(list(doc.Paragraphs)):
        r = p.Range
        if (p.Format.PageBreakBefore and not r.Text.strip("\r\x07 \x0c")
                and r.InlineShapes.Count == 0 and not r.Information(12)
                and r.End < doc.Content.End):
            r.Delete()


def _fresh_end_paragraph(doc) -> int:
    """Start of an empty last paragraph, so text added at the end never joins the
    previous paragraph (e.g. the last capture's picture)."""
    last = doc.Paragraphs(doc.Paragraphs.Count).Range
    if last.Text.strip("\r") or last.InlineShapes.Count:
        doc.Content.InsertParagraphAfter()
    return doc.Content.End - 1


def _replace_robot_tables(doc, titles: set, data_tables: list) -> None:
    """Delete Robot's own data tables (Data - Sections ... Displacements SLS) and put
    ours where the first of them was (else just before Member Verification)."""
    found = _title_paragraphs(doc, titles)
    blocks, anchor = [], None
    for idx, (p, t) in enumerate(found):
        if t in DATA_TITLES:
            end = found[idx + 1][0].Range.Start if idx + 1 < len(found) else doc.Content.End - 1
            blocks.append((p.Range.Start, end))
    for start, end in reversed(blocks):
        doc.Range(start, end).Delete()
    if blocks:
        anchor = blocks[0][0]
    else:
        mv = [p for p, t in found if t == "Member Verification"]
        anchor = mv[0].Range.Start if mv else _fresh_end_paragraph(doc)
    for spec in data_tables:
        anchor = _insert_table_spec(doc, anchor, spec, page_break=spec.title in TABLE_PAGE_BREAK)


WD_BORDERS = (-1, -2, -3, -4)                # top, left, bottom, right


def _frame(borders, top_bottom: float = 1, left_right: float = 8) -> None:
    """Single 1/2 pt lines, 1 pt / 8 pt from the text -- same as the reference books."""
    for b in WD_BORDERS:
        line = borders(b)
        line.LineStyle = 1
        line.LineWidth = 4
        line.Color = -16777216                   # wdColorAutomatic
    borders.DistanceFromTop = borders.DistanceFromBottom = top_bottom
    borders.DistanceFromLeft = borders.DistanceFromRight = left_right


FRAME_STYLES = ("classic", "lines", "band")


def _rule(borders, side: int, width: int, color: int, distance: float = 4) -> None:
    line = borders(side)
    line.LineStyle = 1
    line.LineWidth = width
    line.Color = color
    if side == -3:
        borders.DistanceFromBottom = distance
    else:
        borders.DistanceFromTop = distance


def _add_page_frame(doc, style: str = "lines") -> None:
    """classic: page border (not on the cover) + boxed header and footer, as in the
    reference books.  lines: one accent rule under the header and over the footer.
    band: light-blue header band with an accent rule under it, rule over the footer."""
    for sec in doc.Sections:
        header, footer = sec.Headers(1).Range, sec.Footers(1).Range     # primary
        if style == "classic":
            _frame(sec.Borders)
            sec.Borders.DistanceFrom = 0             # wdBorderDistanceFromText
            sec.Borders.EnableFirstPageInSection = False
            sec.Borders.EnableOtherPagesInSection = True
            for part in (header, footer):
                if part.Text.strip():
                    _frame(part.ParagraphFormat.Borders)
            continue
        if header.Text.strip():
            if style == "band":
                header.ParagraphFormat.Shading.BackgroundPatternColor = TABLE_BAND_FILL
            _rule(header.ParagraphFormat.Borders, -3, 12 if style == "band" else 8, TABLE_HEADER_FILL)
        if footer.Text.strip():
            _rule(footer.ParagraphFormat.Borders, -1, 6, TABLE_HEADER_FILL)


STATUS_COLOR = {"Pass": _rgb(0, 128, 0), "Not Pass": WD_COLOR_RED}


def _fill_information(doc, rows: list) -> None:
    """rows: [{"topic", "status", "note"}] chosen in the panel -> INFORMATION table cells."""
    by_topic = {r["topic"]: r for r in rows}
    for table in doc.Tables:
        head = [table.Cell(1, c).Range.Text.strip("\r\x07 ") for c in range(1, min(table.Columns.Count, 4) + 1)]
        if head != INFO_HEADERS:
            continue
        for r in range(2, table.Rows.Count + 1):
            pick = by_topic.get(table.Cell(r, 2).Range.Text.strip("\r\x07 "))
            if not pick:
                continue
            status = table.Cell(r, 3).Range
            status.MoveEnd(1, -1)                    # keep the end-of-cell mark
            status.Text = pick.get("status", "")
            status.Font.Color = STATUS_COLOR.get(pick.get("status"), 0)
            status.Font.Bold = status.Font.BoldBi = pick.get("status") == "Not Pass"
            note = table.Cell(r, 4).Range
            note.MoveEnd(1, -1)
            note.Text = pick.get("note", "")
        return


def _append_heading(doc, text: str, page_break: bool) -> None:
    start = doc.Content.End - 1
    doc.Range(start, start).InsertAfter(text + "\r")
    _make_heading(doc.Range(start, start + len(text)), page_break)


def build_book(rtf_path: str, out_docx: str, *, template_docx: str, title: str, project: str,
               item_titles: list[str], rows: list, analysis: str, summary: str,
               ratio_image: str | None = None, data_tables: list | None = None,
               frame_style: str = "lines", information_docx: str | None = None,
               information_rows: list | None = None, author: str = "", address: str = "",
               cover_author: str = COVER_AUTHOR, log=print) -> str:
    """data_tables: report_tables.TableSpec list replacing Robot's data tables;
    None keeps Robot's tables (fallback when reading them through the API failed)."""
    from report_tables import ratio_table
    titles = set(item_titles)
    capture_titles = titles - set(STANDARD_ITEMS)
    with word_app() as word:
        doc = word.Documents.Open(os.path.abspath(rtf_path), AddToRecentFiles=False, ConfirmConversions=False)
        try:
            # 1. drop the model's Robot title page (everything before the first item)
            # (no item at all = Printout Composition was empty: the export is only
            # that title page, so none of it belongs in the book)
            found = _title_paragraphs(doc, titles)
            cut = found[0][0].Range.Start if found else doc.Content.End - 1
            if cut > 0:
                doc.Range(0, cut).Delete()

            # 2. a title seen before (re-run AUTOREPORT) -> delete that repeat block
            found = _title_paragraphs(doc, titles)
            seen, repeats = set(), []
            for idx, (p, t) in enumerate(found):
                if t in seen:
                    end = found[idx + 1][0].Range.Start if idx + 1 < len(found) else doc.Content.End - 1
                    repeats.append((p.Range.Start, end))
                seen.add(t)
            for start, end in reversed(repeats):
                doc.Range(start, end).Delete()
            _captures_first(doc, titles, capture_titles)

            if data_tables is not None:
                _replace_robot_tables(doc, titles, data_tables)

            # 3. capture images to text width (not the small icons inside Member Verification)
            max_w, max_h = _usable(doc)
            found = _title_paragraphs(doc, titles)
            blocks = []
            for idx, (p, t) in enumerate(found):
                end = found[idx + 1][0].Range.Start if idx + 1 < len(found) else doc.Content.End
                if t in capture_titles:
                    blocks.append((p.Range.Start, end))
            for shape in doc.InlineShapes:
                s = shape.Range.Start
                if any(a <= s < b for a, b in blocks):
                    _fit(shape, max_w, max_h * 0.6)
            sv_shape = None
            for shape in doc.InlineShapes:
                for p, t in found:
                    if t == STRUCTURE_VIEW and p.Range.Start <= shape.Range.Start:
                        sv_shape = shape
                        break
                if sv_shape:
                    break

            # 4. headings: style, red, rename, page breaks
            for p, t in reversed(_title_paragraphs(doc, titles)):
                rng = p.Range
                rng.MoveEnd(1, -1)
                new = display_title(t)
                if new != t:
                    rng.Text = new
                _make_heading(rng, page_break=(t in capture_titles or t in BREAK_BEFORE))

            # 5. Ratio of Efficiency before Member Verification
            #    (no Member Verification exported -> at the end, before the analysis)
            mv = [p for p in doc.Paragraphs if _para_text(p) == "Member Verification"]
            pos = mv[0].Range.Start if mv else _fresh_end_paragraph(doc)
            if mv and not rows:
                doc.Range(pos, doc.Content.End - 1).Delete()   # no member selected -> no MV block
                pos = doc.Content.End - 1
            if rows:
                _insert_table_spec(doc, pos, ratio_table(rows), page_break=True)
            elif ratio_image:
                doc.Range(pos, pos).InsertBefore(RATIO_HEADING + "\r")
                _make_heading(doc.Range(pos, pos + len(RATIO_HEADING)), page_break=True)
                at = pos + len(RATIO_HEADING) + 1
                doc.Range(at, at).InsertParagraphBefore()
                pic = doc.InlineShapes.AddPicture(os.path.abspath(ratio_image), False, True, doc.Range(at, at))
                _fit(pic, max_w, max_h * 0.85)

            if rows:
                _order_members(doc, [r.member for r in rows], log)
            _member_per_page(doc)
            _drop_empty_page_breaks(doc)
            _drop_symbol_fonts(doc)

            # 6. analysis + summary at the end
            _append_heading(doc, ANALYSIS_HEADING, page_break=True)
            if sv_shape is not None:
                start = doc.Content.End - 1
                doc.Range(start, start).FormattedText = sv_shape.Range.FormattedText
                doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertAfter("\r")
            _thai_paragraphs(doc.Content, analysis)
            _append_heading(doc, SUMMARY_HEADING, page_break=False)
            _thai_paragraphs(doc.Content, summary)

            # 7. cover + Design Criteria in front; cover page without the Robot header
            doc.Range(0, 0).InsertFile(os.path.abspath(template_docx))
            if information_docx:     # inspection-report book: INFORMATION page after the cover
                crit = next((p for p in doc.Paragraphs if _para_text(p) == CRITERIA_HEADING), None)
                at = crit.Range.Start if crit is not None else 0
                doc.Range(at, at).InsertFile(os.path.abspath(information_docx))
                if information_rows:
                    _fill_information(doc, information_rows)
            # cover Author line: the first paragraph starting "Author:" is the cover's
            # ("" leaves the line empty so the cover keeps its layout)
            _replace_paragraph_text(doc, "Author:", f"Author: {cover_author}" if cover_author else "")
            for key, val in (("{TITLE}", title), ("{PROJECT}", project)):
                # FindText, MatchCase, WholeWord, Wildcards, SoundsLike, AllForms,
                # Forward, Wrap(wdFindContinue), Format, ReplaceWith, Replace(wdReplaceAll)
                doc.Content.Find.Execute(key, True, False, False, False, False, True, 1, False, val, 2)
            sec = doc.Sections(1)
            sec.PageSetup.DifferentFirstPageHeaderFooter = True
            sec.Headers(WD_HEADER_FIRST_PAGE).Range.Text = ""
            sec.Footers(WD_HEADER_FIRST_PAGE).Range.Text = ""
            _set_header_fields(doc, author, address)
            _add_page_frame(doc, frame_style)

            # Robot's RTF opens in Word 2003 compatibility mode; the mode can only be
            # changed once the document is a .docx, so save, upgrade, save again
            doc.SaveAs2(os.path.abspath(out_docx), WD_FORMAT_DOCX)
            doc.SetCompatibilityMode(WD_CURRENT_MODE)
            doc.Save()
        finally:
            doc.Close(0)
    mark_thai_runs(out_docx)
    return out_docx
