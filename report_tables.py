"""Data tables of the AUTOREPORT book, built by the program instead of Robot's
Printout tables. Pure: values arrive already converted to display units
(mm, kgf, kgf·m, kgf/cm², deg); report_word renders TableSpec into Word."""
from dataclasses import dataclass, field


@dataclass
class TableSpec:
    title: str
    headers: list
    rows: list
    align: list          # 'l' | 'r' | 'c' per column
    widths: list         # percent of text width, sums to 100
    note: str = ""       # small line under the title, e.g. which cases
    danger_cells: list = field(default_factory=list)   # (row index in rows, column) shown red bold


@dataclass
class SectionInfo:
    name: str
    members: list
    ax_mm2: float
    iy_mm4: float
    iz_mm4: float
    material: str


@dataclass
class MaterialInfo:
    name: str
    e_kgf_cm2: float
    g_kgf_cm2: float
    nu: float
    density_kgf_m3: float
    fy_kgf_cm2: float


@dataclass
class CaseInfo:
    number: int
    name: str
    nature: str
    analysis: str


@dataclass
class ComboInfo:
    number: int
    name: str
    kind: str            # ULS / SLS
    factors: list | None  # [(case number, factor)]; None = Robot's automatic code combination


@dataclass
class Extreme:
    component: str       # column header incl. unit, e.g. "FX (kgf)"
    max_value: float
    max_node: int
    max_case: str
    min_value: float
    min_node: int
    min_case: str


def fmt_num(value: float, decimals: int) -> str:
    return f"{value:,.{decimals}f}"


def compress_ranges(numbers: list) -> str:
    nums = sorted(set(numbers))
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        parts.append(str(nums[i]) if i == j else f"{nums[i]}-{nums[j]}")
        i = j + 1
    return " ".join(parts)


def _factor(f: float) -> str:
    return f"{f:g}"


CODE_COMBINATION_TEXT = "Automatic code combination (envelope)"


def combo_definition(factors: list) -> str:
    """[(1,1.05),(2,1.05),(4,1.27)] -> '1.05×(1+2) + 1.27×4' (cases grouped by equal factor,
    groups in order of first appearance)."""
    groups = {}
    for case, f in factors:
        groups.setdefault(round(f, 6), []).append(case)
    terms = []
    for f, cases in groups.items():
        body = str(cases[0]) if len(cases) == 1 else "(" + "+".join(map(str, cases)) + ")"
        terms.append(f"{_factor(f)}×{body}")
    return " + ".join(terms)


def sections_table(sections: list) -> TableSpec:
    return TableSpec(
        "Section Properties",
        ["Section", "Members", "A (mm²)", "Iy (mm⁴)", "Iz (mm⁴)", "Material"],
        [[s.name, compress_ranges(s.members), fmt_num(s.ax_mm2, 0), fmt_num(s.iy_mm4, 0),
          fmt_num(s.iz_mm4, 0), s.material] for s in sections],
        ["l", "l", "r", "r", "r", "l"],
        [20, 25, 11, 15, 15, 14])


def materials_table(materials: list) -> TableSpec:
    return TableSpec(
        "Materials",
        ["Material", "E (kgf/cm²)", "G (kgf/cm²)", "Poisson", "Density (kgf/m³)", "Fy (kgf/cm²)"],
        [[m.name, fmt_num(m.e_kgf_cm2, 0), fmt_num(m.g_kgf_cm2, 0), fmt_num(m.nu, 2),
          fmt_num(m.density_kgf_m3, 0), fmt_num(m.fy_kgf_cm2, 0)] for m in materials],
        ["l", "r", "r", "r", "r", "r"],
        [22, 16, 16, 10, 18, 18])


def cases_table(cases: list) -> TableSpec:
    return TableSpec(
        "Load Cases",
        ["No.", "Name", "Type", "Analysis"],
        [[str(c.number), c.name, c.nature, c.analysis] for c in cases],
        ["c", "l", "l", "l"],
        [8, 52, 16, 24])


def combos_table(combos: list) -> TableSpec:
    return TableSpec(
        "Load Combinations",
        ["No.", "Name", "Type", "Definition"],
        [[str(c.number), c.name, c.kind,
          combo_definition(c.factors) if c.factors is not None else CODE_COMBINATION_TEXT] for c in combos],
        ["c", "l", "c", "l"],
        [7, 45, 8, 40])


def ratio_table(rows: list) -> TableSpec:
    """rows: report_ratio.RatioRow, already in the order to print."""
    return TableSpec(
        "Maximum Ratio of Efficiency",
        ["Member", "Section", "Material", "Lay", "Laz", "Ratio", "Case"],
        [[str(r.member), r.section, r.material, fmt_num(r.lay, 2), fmt_num(r.laz, 2),
          fmt_num(r.ratio, 2), r.case] for r in rows],
        ["c", "l", "l", "r", "r", "r", "l"],
        [11, 19, 14, 8, 8, 8, 32],
        danger_cells=[(i, 5) for i, r in enumerate(rows) if r.ratio > 1.0])


def extremes_table(title: str, extremes: list, decimals: int, note: str = "") -> TableSpec:
    rows = []
    for label, val, node, case in (("MAX", "max_value", "max_node", "max_case"),
                                   ("MIN", "min_value", "min_node", "min_case")):
        rows.append([label] + [fmt_num(getattr(e, val), decimals) for e in extremes])
        rows.append(["Node"] + [str(getattr(e, node)) for e in extremes])
        rows.append(["Case"] + [str(getattr(e, case)) for e in extremes])
    n = len(extremes)
    first = 12
    rest = [(100 - first) // n] * n
    rest[-1] += 100 - first - sum(rest)
    return TableSpec(title, [""] + [e.component for e in extremes], rows,
                     ["l"] + ["r"] * n, [first] + rest, note)
