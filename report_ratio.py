"""Steel verification results for AUTOREPORT: rank members by Ratio and pick which
ones go into the book. The pure part (no win32com import at module level) is
also imported by ROBOT_LAUNCHER.py for the report panel."""
import re
from dataclasses import dataclass

RATIO_PREFIX = "#RATIO "
REPORT_PROMPT = "ข้อมูลเล่มรายงาน:"
# AUTOREPORT asks the user to open Printout Composition (launcher: OK / Cancel popup)
PC_OPEN_PROMPT = "กรุณากดเปิด Printout Composition หากกดเปิดแล้ว กด ตกลง"

SAFE_ANALYSIS = "โครงสร้างมี Ratio of Efficiency น้อยกว่า 1.00 ถือว่าปลอดภัย"
SAFE_SUMMARY = "สามารถก่อสร้างได้อย่างปลอดภัย"


@dataclass(frozen=True)
class RatioRow:
    member: int
    ratio: float
    section: str
    material: str
    lay: float
    laz: float
    case: str


def section_type(section: str) -> str:
    """Leading letters of the section name (TUBS 100x100x3.2 -> TUBS, HE200A -> HE);
    a name that starts with a digit keeps its whole first token (2L 50x50x5 -> 2L)."""
    token = section.strip().split()[0].upper() if section.strip() else ""
    m = re.match(r"[A-Z]+", token)
    return m.group(0) if m else token


def _by_ratio(rows):
    return sorted(rows, key=lambda r: (-r.ratio, r.member))


def select_members(rows: list[RatioRow], mode: int, top_n: int = 4) -> list[RatioRow]:
    """mode 1: max per full section name, 2: max per section type, 3: top_n overall."""
    ranked = _by_ratio(rows)
    if mode == 3:
        return ranked[:top_n]
    key = (lambda r: r.section) if mode == 1 else (lambda r: section_type(r.section))
    best = {}
    for r in ranked:
        best.setdefault(key(r), r)
    return _by_ratio(best.values())


def parse_member_list(text: str) -> list[int]:
    """Member numbers typed in the panel: spaces/commas, junk ignored, duplicates dropped."""
    out = []
    for tok in re.split(r"[\s,]+", text.strip()):
        if tok.isdigit() and int(tok) not in out:
            out.append(int(tok))
    return out


STATUS_CHOICES = ("Pass", "Not Pass")
NOTE_CHOICES = ("", "เสริมโครงสร้าง")
INFO_PREFIX = "#INFO_TOPIC "


def default_status(rows: list[RatioRow]) -> tuple[str, str]:
    """Suggested INFORMATION status/note: Not Pass + strengthening when any Ratio > 1.00."""
    if rows and max(r.ratio for r in rows) > 1.0:
        return "Not Pass", "เสริมโครงสร้าง"
    return "Pass", ""


def format_info_topic(topic: str) -> str:
    return INFO_PREFIX + _clean(topic)


def parse_info_topic(line: str) -> str | None:
    s = line.strip()
    return s[len(INFO_PREFIX.strip()):].strip() if s.startswith(INFO_PREFIX.strip()) else None


def default_texts(rows: list[RatioRow]) -> tuple[str, str]:
    if rows and max(r.ratio for r in rows) <= 1.0:
        return SAFE_ANALYSIS, SAFE_SUMMARY
    return "", ""


# ---- Robot (RobotOM steel design API) ------------------------------------------

I_DSM_STEEL = 1
I_DCPVT_MEMBERS_VERIF = 1
I_DCPLST_ULTIMATE, I_DCPLST_SERVICEABILITY = 1, 2


def combo_lists(robot) -> tuple[list[int], list[int]]:
    """(ULS combination numbers, SLS combination numbers) of the open model."""
    import win32com.client.dynamic as dyn
    col = robot.Project.Structure.Cases.GetAll()
    uls, sls = [], []
    for i in range(1, col.Count + 1):
        case = col.Get(i)
        if case.Type not in (1, 2):
            continue
        try:
            ctype = dyn.Dispatch(case).CombinationType
        except Exception:
            continue
        if ctype == 0:
            uls.append(case.Number)
        elif ctype == 1:
            sls.append(case.Number)
    return sorted(uls), sorted(sls)


def all_bar_numbers(robot) -> list[int]:
    bars = robot.Project.Structure.Bars.GetAll()
    return sorted(bars.Get(i).Number for i in range(1, bars.Count + 1))


def rank_in_batches(members: list[int], verify, chunk: int = 200, pause: float = 1.0,
                    sleep=None, progress=print) -> list[RatioRow]:
    """Ratio of every member, solved `chunk` members at a time with a rest between
    solves, so a model with thousands of bars never goes to Robot in one piece.
    verify(members) -> list[RatioRow] (e.g. run_verification bound to robot/uls)."""
    import time
    rest = sleep or time.sleep
    rows: list[RatioRow] = []
    for i in range(0, len(members), chunk):
        if i:
            rest(pause)
        part = members[i:i + chunk]
        progress(f"  คำนวณ Ratio member {i + 1}-{i + len(part)} จาก {len(members)}")
        rows += verify(part)
    return rows


def run_verification(robot, members: list[int], uls: list[int],
                     sls: list[int] | None = None) -> list[RatioRow]:
    """Steel member verification of `members` through RDimServer. Its results are
    also what the next exported report prints under Member Verification. Results
    only exist inside this process, so they are read right away."""
    if not members or not uls:
        return []
    srv = robot.Kernel.GetExtension("RDimServer")
    srv.Mode = I_DSM_STEEL
    eng = srv.CalculEngine
    par = eng.GetCalcParam()
    stream = srv.Connection.GetStream()
    stream.Clear()
    stream.WriteText(" ".join(map(str, members)))
    par.SetObjsList(I_DCPVT_MEMBERS_VERIF, stream)
    par.SetLimitState(I_DCPLST_ULTIMATE, 1)
    par.SetLimitState(I_DCPLST_SERVICEABILITY, 1 if sls else 0)
    stream.Clear()
    stream.WriteText(" ".join(map(str, uls)))
    par.SetUlsLoadsList(stream)
    if sls:
        stream.Clear()
        stream.WriteText(" ".join(map(str, sls)))
        par.SetSlsLoadsList(stream)
    eng.SetCalcParam(par)
    eng.Solve(None)
    res = eng.Results()
    if res is None:
        return []
    rows = []
    for i in range(res.ObjectsCount):          # ObjectUsrNo is 0-based
        no = res.ObjectUsrNo(i)
        d = res.Get(no)
        rows.append(RatioRow(int(no), float(d.Ratio), d.ProfileName, d.MaterialName,
                             float(d.Lay), float(d.Laz), d.GovernCaseName))
    return rows


# ---- console protocol -----------------------------------------------------------

def _clean(text: str) -> str:
    return text.replace("|", "/").replace("\r", " ").replace("\n", " ")


def format_row(r: RatioRow) -> str:
    return RATIO_PREFIX + "|".join([
        str(r.member), f"{r.ratio:.4f}", _clean(r.section), _clean(r.material),
        f"{r.lay:.2f}", f"{r.laz:.2f}", _clean(r.case)])


def parse_row(line: str) -> RatioRow | None:
    s = line.strip()
    if not s.startswith(RATIO_PREFIX.strip()):
        return None
    parts = s[len(RATIO_PREFIX.strip()):].strip().split("|")
    if len(parts) != 7:
        return None
    try:
        return RatioRow(int(parts[0]), float(parts[1]), parts[2], parts[3],
                        float(parts[4]), float(parts[5]), parts[6])
    except ValueError:
        return None
