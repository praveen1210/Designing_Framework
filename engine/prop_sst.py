"""
PROP TYPE SST calculation engine for the three sheets of PROP_Calculator(Square).xlsx:

  SST-BODY  "BODY EXTN"  'PROP TYPE SST-BODY'
  SST-LEG   "LEG EXTN"   'PROP TYPE SST-LEG'
  SST-RC    "RC"         'PROP TYPE SST-RC'

    D = F91 + 2tan*ext
    BODY: L1 = D - 2tan*H1      L2 = D      L3 = D + 2tan*H3
    LEG : L1 = (D - 2tan*H1)/2  L2 = D/2    L3 = (D + 2tan*H3)/2
    RC  : as LEG, plus top of existing stub  LT = (D + 2tan*E87)/2,  E87 = C25 - C27 - C17

Keep this file and web/prop_engine.js in step: both are checked against the
same golden values (tests/expected_sst.json).
"""
from __future__ import annotations

import math
from dataclasses import dataclass, asdict, field, replace

SHEETS = {
    "SST-BODY": {"title": "PROP TYPE SST-BODY", "label": "BODY EXTN", "mode": "body"},
    "SST-LEG": {"title": "PROP TYPE SST-LEG", "label": "LEG EXTN", "mode": "half"},
    "SST-RC": {"title": "PROP TYPE SST-RC", "label": "RC", "mode": "rc"},
}
BODY_EXTENSIONS = [-3000, -1500, 0, 1500, 3000, 4500, 6000, 7500, 9000]

# Excel "=150-T35": 150 is hard-coded in the sheet. Kept identical to the Excel on purpose.
ANGLE_FLANGE_FOR_GAUGE = 150

PROJECT_TEXT = (
    'TRANSMISSION LINE PACKAGE TL04 FOR ±800KV HVDC BIPOLE LINE (HEXA LAPWING) BETWEEN KPS2 (HVDC) '
    '& NAGPUR (HVDC) (WITH DEDICATED METALLIC RETURN) - PART-4 ASSOCIATED WITH "TRANSMISSION SYSTEM '
    'FOR EVACUATION OF POWER FROM POTENTIAL RENEWABLE ENERGY ZONE IN KHAVDA AREA OF GUJARAT UNDER '
    'PHASE-V (8GW) PART A" THROUGH TARIFF BASED COMPETITIVE BIDDING (TBCB) ROUTE; SPECIFICATION NO.: '
    'CC/T/W-TW/DOM/A04/24/04450'
)


TITLE_BODY = ('GA OF PROP TYPE SST\n(-3M TO 9M EXTN.)\nFOR TOWER TYPE-"DC(15°-30°)"\n'
              '(765KV D/C HEXA. ACSR ZEBRA) \n(WIND ZONE - 3)')
TITLE_RC = ('GA OF 2M RC PROP TYPE SST\n(-3M TO 9M EXTN.)\nFOR TOWER TYPE-"DC(15°-30°)"\n'
            '(765KV D/C HEXA. ACSR ZEBRA) \n(WIND ZONE - 3)\n(ONE CORNER ONLY)')


# ---------------- which cell holds what, per sheet ----------------
def _col_num(c: str) -> int:
    v = 0
    for ch in c:
        v = v * 26 + ord(ch) - 64
    return v


def _col(c: str, n: int = 0) -> str:
    v, s = _col_num(c) + n, ""
    while v > 0:
        v, r = divmod(v - 1, 26)
        s = chr(65 + r) + s
    return s


def _shift(ref: str, n: int) -> str:
    letters = "".join(ch for ch in ref if ch.isalpha())
    return _col(letters, n) + ref[len(letters):]


BASE_CELLS = {
    # inputs
    "top_of_stub_height": "C18", "conc_to_gl": "C25", "stub_below_gl": "C40",
    "leg_width": "B32", "leg_size_text_2": "B31", "leg_size_text_3": "B30",
    "hole_text": "Y30", "slotted_hole_text": "N33", "plate_dim_1": "W31", "plate_dim_2": "W32",
    "hole_gap": "T35", "angle_size_text": "S37", "slope_vertical": "AD32", "slope_horizontal": "AE37",
    "base_width_conc_lvl": "F91", "tower_slope_label": "AD40",
    # calculated labels on the drawing
    "gauge_half": "S35", "gauge_half_2": "U35", "slope_horizontal_2": "AH34",
    "slope_face_length": "AF32", "slope_develop_length": "AG31",
    # title block
    "rev_date": "L60", "rev_no": "P60", "rev_desc": "R60", "rev_designed": "AA60", "rev_checked": "AC60",
    "rev_drawn": "AE60", "rev_checked_2": "AG60", "rev_approved": "AI60",
    "client": "L65", "project": "N71",
    "dsgn_name": "N75", "drwn_name": "N76", "chkd_name": "N77", "appd_name": "N78",
    "dsgn_date": "P75", "drwn_date": "P76", "chkd_date": "P77", "appd_date": "P78",
    "job_no": "N73", "title": "R74",
}
NOT_SHIFTED = {"top_of_stub_height", "conc_to_gl", "stub_below_gl", "leg_width",
               "leg_size_text_2", "leg_size_text_3", "base_width_conc_lvl"}
DOC_NO_BASE = "N O P Q R S T U V W X Y Z AA AB AC AD AE AF AG".split()   # the 20 Excel cells of the strip
DOC_NO_BOXES = 25   # the strip is drawn (and exported) as 25 boxes


def _build_cells(sheet: str) -> dict:
    rc = sheet == "SST-RC"
    cells = {k: (_shift(v, 2) if rc and k not in NOT_SHIFTED else v) for k, v in BASE_CELLS.items()}
    if rc:
        cells.update(top_of_stub_height="C17", rc_conc_to_gl="C27", rc_height="C29")
    cells["doc_no"] = [(_col(c, 2) if rc else c) + "80" for c in DOC_NO_BASE]
    keys = (["l1", "l1_diag", "l2", "l2_diag", "lt", "lt_diag", "l3", "l3_diag"] if rc
            else ["l1", "l1_diag", "l2", "l2_diag", "l3", "l3_diag"])
    cells["table"] = [(chr(69 + i), k) for i, k in enumerate(keys)]   # E, F, G, ...
    return cells


SHEET_CELLS = {s: _build_cells(s) for s in SHEETS}

# Excel cells of the calculation block, per sheet (used by the golden-value export)
RESULT_CELLS = {
    "SST-BODY": {
        "slope_face_length": "AF32", "slope_develop_length": "AG31", "slope_horizontal_2": "AH34",
        "gauge_total": "N88", "gauge_half": "N89", "conc_to_bottom_of_stub": "I87", "bottom_vertical_diff": "I88",
        "tan": "I90", "angle_deg": "J90", "two_tan": "I91", "face": "I92", "face_x2200": "J92",
        "develop": "I93", "develop_x2200": "J93", "second_slope_tan": "I95", "second_slope_deg": "J95",
        "second_slope_cos": "I97", "l1_height": "F93", "l3_height": "F94",
    },
}
RESULT_CELLS["SST-LEG"] = dict(RESULT_CELLS["SST-BODY"])
RESULT_CELLS["SST-RC"] = {
    "slope_face_length": "AH32", "slope_develop_length": "AI31", "slope_horizontal_2": "AJ34",
    "gauge_total": "P88", "gauge_half": "P89", "conc_to_bottom_of_stub": "K87", "bottom_vertical_diff": "K88",
    "tan": "K90", "angle_deg": "L90", "two_tan": "K91", "face": "K92", "face_x2200": "L92",
    "develop": "K93", "develop_x2200": "L93", "second_slope_tan": "K95", "second_slope_deg": "L95",
    "second_slope_cos": "K97", "l1_height": "F93", "l3_height": "F94",
    "existing_stub_height": "E87",
}

LINK_KEYS = ["rev_designed", "rev_checked", "rev_drawn", "rev_approved", "chkd_date", "appd_date"]


@dataclass
class SstInputs:
    top_of_stub_height: float = 774.29
    conc_to_gl: object = 225            # RC: blank -> C27 + C29
    stub_below_gl: float = 3300
    leg_width: float = 250
    leg_size_text_2: str = "X250"
    leg_size_text_3: str = "X18(H)"
    hole_text: str = "17.5Ø HOLE"
    slotted_hole_text: str = "17.5Ø HOLE\nSLOTTED HOLE"
    plate_dim_1: float = 70
    plate_dim_2: float = 50
    hole_gap: float = 30
    angle_size_text: str = "L150X150X12"
    slope_vertical: float = 40595
    slope_horizontal: float = 10940
    base_width_conc_lvl: float = 25365.76
    rc_conc_to_gl: float = 225          # RC only: C27
    rc_height: float = 2000             # RC only: C29

    # ---- drawing labels / title block (text only, no calculation) ----
    tower_slope_label: str = "TOWER SLOPE"
    balloon_mark: str = "51"
    logo: str = "POWERGRID"
    rev_date: str = "04.09.2026"
    rev_no: str = "0"
    rev_desc: str = "First Submission for approval"
    rev_designed: str = ""     # blank = Excel link (DSGN name)
    rev_checked: str = ""      # blank = Excel link (the label "CHKD")
    rev_drawn: str = ""        # blank = Excel link (CHKD name)
    rev_checked_2: str = "FD"
    rev_approved: str = ""     # blank = Excel link (APPD name)
    client: str = "POWER GRID CORPORATION OF INDIA LTD"
    project: str = PROJECT_TEXT
    dsgn_name: str = "UMW"
    drwn_name: str = "CRV"
    chkd_name: str = "CRV"
    appd_name: str = "RJR"
    dsgn_date: str = "03.12.25"
    drwn_date: str = "03.12.25"
    chkd_date: str = ""        # blank = Excel link (DSGN date)
    appd_date: str = ""        # blank = Excel link (CHKD date)
    doc_no: str = "O240-T-TL-0S-DC-XXXX"
    job_no: str = "O24016-T-TL"
    title: str = TITLE_BODY

    @classmethod
    def from_dict(cls, d: dict, sheet: str = "SST-BODY") -> "SstInputs":
        known = {k: v for k, v in d.items() if k in cls.__dataclass_fields__}
        return replace(default_inputs(sheet), **known)


def default_inputs(sheet: str = "SST-BODY") -> SstInputs:
    """Values saved in the Excel for each sheet."""
    if sheet == "SST-LEG":
        return SstInputs(base_width_conc_lvl=455055)
    if sheet == "SST-RC":
        return SstInputs(conc_to_gl="", title=TITLE_RC)   # C25 = C27 + C29
    return SstInputs()


def _blank(v) -> bool:
    return v is None or str(v).strip() == ""


def conc_to_gl(inp: SstInputs, sheet: str) -> float:
    if sheet == "SST-RC" and _blank(inp.conc_to_gl):
        return float(inp.rc_conc_to_gl) + float(inp.rc_height)
    return float(inp.conc_to_gl)


@dataclass
class SstRow:
    body_extn: int
    label: str
    l1: float
    l1_diag: float
    l2: float
    l2_diag: float
    l3: float
    l3_diag: float
    lt: float | None = None        # RC: top of existing stub
    lt_diag: float | None = None


@dataclass
class SstResult:
    sheet: str
    conc_to_gl: float
    slope_face_length: float
    slope_develop_length: float
    slope_horizontal_2: float
    gauge_total: float
    gauge_half: float
    conc_to_bottom_of_stub: float
    bottom_vertical_diff: float
    tan: float
    angle_deg: float
    two_tan: float
    face: float
    face_x2200: float
    develop: float
    develop_x2200: float
    second_slope_tan: float
    second_slope_deg: float
    second_slope_cos: float
    l1_height: float
    l3_height: float
    existing_stub_height: float | None = None
    rows: list[SstRow] = field(default_factory=list)

    def to_dict(self) -> dict:
        return asdict(self)


def extn_label(ext: int) -> str:
    sign = "-" if ext < 0 else "+"
    return f"{sign}{abs(ext) / 1000:.1f}M BODY EXTN"


def title_block(inp: SstInputs) -> dict:
    """Text for each title-block field, following the Excel links when left blank."""
    def pick(v, linked):
        return str(linked) if _blank(v) else str(v)
    chkd_date = pick(inp.chkd_date, inp.dsgn_date)
    t = {
        "tower_slope_label": inp.tower_slope_label, "balloon_mark": inp.balloon_mark,
        "rev_date": inp.rev_date, "rev_no": inp.rev_no, "rev_desc": inp.rev_desc,
        "rev_designed": pick(inp.rev_designed, inp.dsgn_name),
        "rev_checked": pick(inp.rev_checked, "CHKD"),
        "rev_drawn": pick(inp.rev_drawn, inp.chkd_name),
        "rev_checked_2": inp.rev_checked_2,
        "rev_approved": pick(inp.rev_approved, inp.appd_name),
        "client": inp.client, "project": inp.project, "job_no": inp.job_no, "title": inp.title,
        "dsgn_name": inp.dsgn_name, "drwn_name": inp.drwn_name, "chkd_name": inp.chkd_name, "appd_name": inp.appd_name,
        "dsgn_date": inp.dsgn_date, "drwn_date": inp.drwn_date,
        "chkd_date": chkd_date, "appd_date": pick(inp.appd_date, chkd_date),
    }
    t = {k: "" if v is None else str(v) for k, v in t.items()}
    doc = str(inp.doc_no or "")
    t["doc_no"] = [doc[i] if i < len(doc) else "" for i in range(DOC_NO_BOXES)]
    return t


def calculate(inp: SstInputs, sheet: str = "SST-BODY") -> SstResult:
    if sheet not in SHEETS:
        raise ValueError(f"Unknown sheet {sheet!r}, use one of {list(SHEETS)}")
    mode = SHEETS[sheet]["mode"]
    ad32 = float(inp.slope_vertical)
    ae37 = float(inp.slope_horizontal)
    if ad32 == 0:
        raise ValueError("Slope vertical cannot be 0")

    ah34 = ae37
    af32 = round(math.sqrt(ae37 ** 2 + ad32 ** 2), 3)
    ag31 = round(math.sqrt(af32 ** 2 + ah34 ** 2), 3)
    n88 = ANGLE_FLANGE_FOR_GAUGE - float(inp.hole_gap)
    n89 = n88 / 2

    c25 = conc_to_gl(inp, sheet)
    i86 = float(inp.leg_width)
    i87 = float(inp.stub_below_gl) + c25
    i90 = ae37 / ad32
    i91 = i90 * 2
    i92 = af32 / ad32
    i93 = ag31 / ad32
    i95 = ah34 / af32
    i97 = ag31 / af32
    i88 = (i95 * i86) / i93

    f91 = float(inp.base_width_conc_lvl)
    f92 = i91
    f93 = float(inp.top_of_stub_height)
    f94 = i87 - i88
    e87 = c25 - float(inp.rc_conc_to_gl) - f93 if mode == "rc" else None

    rows = []
    for ext in BODY_EXTENSIONS:
        d = f91 + f92 * ext
        if mode == "body":
            e, g, i = d - f92 * f93, d, d + f92 * f94
        else:
            e, g, i = (d - f92 * f93) / 2, d / 2, (d + f92 * f94) / 2
        row = SstRow(body_extn=ext, label=extn_label(ext),
                     l1=e, l1_diag=math.sqrt(2 * e * e), l2=g, l2_diag=math.sqrt(2 * g * g),
                     l3=i, l3_diag=math.sqrt(2 * i * i))
        if mode == "rc":
            row.lt = (d + f92 * e87) / 2
            row.lt_diag = math.sqrt(2 * row.lt * row.lt)
        rows.append(row)

    return SstResult(
        sheet=sheet, conc_to_gl=c25,
        slope_face_length=af32, slope_develop_length=ag31, slope_horizontal_2=ah34,
        gauge_total=n88, gauge_half=n89,
        conc_to_bottom_of_stub=i87, bottom_vertical_diff=i88,
        tan=i90, angle_deg=math.degrees(math.atan(i90)), two_tan=i91,
        face=i92, face_x2200=2200 * i92, develop=i93, develop_x2200=2200 * i93,
        second_slope_tan=i95, second_slope_deg=math.degrees(math.atan(i95)),
        second_slope_cos=i97, l1_height=f93, l3_height=f94,
        existing_stub_height=e87, rows=rows,
    )


if __name__ == "__main__":
    import argparse
    import json

    ap = argparse.ArgumentParser(description="Print the body extension table")
    ap.add_argument("inputs", nargs="?", help="inputs .json (as saved from the web page)")
    ap.add_argument("--sheet", choices=list(SHEETS))
    a = ap.parse_args()
    data = json.load(open(a.inputs, encoding="utf-8")) if a.inputs else {}
    sheet = a.sheet or data.get("sheet", "SST-BODY")
    res = calculate(SstInputs.from_dict(data.get("inputs", data), sheet), sheet)
    rc = sheet == "SST-RC"
    print(SHEETS[sheet]["title"])
    head = ["L1", "L1 DIAG", "L2", "L2 DIAG"] + (["LT", "LT DIAG"] if rc else []) + ["L3", "L3 DIAG"]
    print(f"{'BODY EXTN':<18}" + "".join(f"{h:>12}" for h in head))
    for r in res.rows:
        vals = [r.l1, r.l1_diag, r.l2, r.l2_diag] + ([r.lt, r.lt_diag] if rc else []) + [r.l3, r.l3_diag]
        print(f"{r.label:<18}" + "".join(f"{v:>12.2f}" for v in vals))
