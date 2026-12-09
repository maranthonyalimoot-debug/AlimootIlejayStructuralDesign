"""
Builds Lateral_Checks_Paste.xlsx - the copy-paste (no API) version of the lateral checks.

    python build_paste_workbook.py ..\\Lateral_Checks_Paste.xlsx

Each check sheet has yellow PASTE areas on the right (from column T). Paste the ETABS table (with its header
row) into the yellow cell; the results on the left of the same sheet update. Columns are found by their header
names, so a pasted title row ("TABLE: ...") or units row is fine.
"""
import sys

import openpyxl
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

OUT = sys.argv[1] if len(sys.argv) > 1 else "Lateral_Checks_Paste.xlsx"
NS = 50              # story rows per table
P0 = 9               # first row of every paste area
PROWS = 3000         # rows per paste area
PCOLS = 26           # columns per paste area
PASTE_COL = 20       # paste areas start in column T
GAP = 2

# ------------------------------------------------------------------ styles
NAVY = "1F3864"
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT = "Arial"
F_TITLE = Font(name=FONT, bold=True, size=14, color=NAVY)
F_NOTE = Font(name=FONT, size=9, color="595959")
F_HDR = Font(name=FONT, bold=True, size=10, color="FFFFFF")
F_BOLD = Font(name=FONT, bold=True, size=10)
F_TXT = Font(name=FONT, size=10)
F_MAN = Font(name=FONT, size=10, color="0000FF")
F_SEC = Font(name=FONT, bold=True, size=11, color="FFFFFF")
FILL = lambda c: PatternFill("solid", start_color=c, end_color=c)
FL_HDR, FL_KEY, FL_MAN, FL_SUB = FILL(NAVY), FILL("D9E1F2"), FILL("FFFF00"), FILL("D9E1F2")
FL_PASTE, FL_PASTEHDR = FILL("FFF2CC"), FILL("BF8F00")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
MID = Alignment(horizontal="center", vertical="center")
WRAP = Alignment(wrap_text=True, vertical="top")

STATUS = [  # (condition on {c}, fill, font colour) - first match wins
    ('LEFT({c},4)="FAIL"', "F8CBAD", "9C0006"), ('LEFT({c},5)="CHECK"', "F8CBAD", "9C0006"),
    ('LEFT({c},3)="P-Δ"', "FFEB9C", "9C5700"), ('LEFT({c},3)="NOT"', "F2F2F2", "595959"),
    ('LEFT({c},7)="MISSING"', "F2F2F2", "595959"), ('LEFT({c},5)="EMPTY"', "F2F2F2", "595959"),
    ('LEFT({c},4)="EXCL"', "F2F2F2", "7F7F7F"), ('LEFT({c},3)="YES"', "FFEB9C", "9C5700"),
    ('LEFT({c},4)="WARN"', "FFEB9C", "9C5700"), ('LEFT({c},9)="IRREGULAR"', "FFEB9C", "9C5700"),
    ('LEFT({c},7)="DYNAMIC"', "FFEB9C", "9C5700"), ('LEFT({c},2)="OK"', "C6EFCE", "006100"),
    ('LEFT({c},2)="NO"', "C6EFCE", "006100"), ('LEFT({c},7)="REGULAR"', "C6EFCE", "006100"),
    ('LEFT({c},6)="STATIC"', "C6EFCE", "006100"), ('LEFT({c},4)="INFO"', "DDEBF7", "1F3864"),
]
GREY_DXF = DifferentialStyle(font=Font(color="A6A6A6"))


def status_cf(ws, rng):
    tl = rng.split(":")[0].replace("$", "")
    for cond, fill, fc in STATUS:
        dxf = DifferentialStyle(fill=PatternFill(start_color=fill, end_color=fill, fill_type="solid"), font=Font(color=fc, bold=True))
        ws.conditional_formatting.add(rng, Rule(type="expression", formula=[cond.format(c=tl)], dxf=dxf, stopIfTrue=True))


def dv(ws, cells, opts='"Y,N"'):
    v = DataValidation(type="list", formula1=opts, allow_blank=True)
    ws.add_data_validation(v)
    for c in cells:
        v.add(c)


def put(ws, ref, value=None, font=F_TXT, fill=None, fmt=None, align=None, border=BOX):
    c = ws[ref]
    c.value = value
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def banner(ws, row, text, c1="A", c2="E", color=NAVY):
    ws.merge_cells(f"{c1}{row}:{c2}{row}")
    put(ws, f"{c1}{row}", text, F_SEC, FILL(color), align=Alignment(vertical="center"))
    ws.row_dimensions[row].height = 20


def header(ws, row, heads, start=1, color=NAVY, height=30):
    for j, h in enumerate(heads):
        put(ws, f"{L(start + j)}{row}", h, F_HDR, FILL(color), align=CENTER)
    ws.row_dimensions[row].height = height


def title(ws, text, note, width_to="J"):
    put(ws, "A1", text, F_TITLE, border=None)
    put(ws, "A2", note, F_NOTE, align=WRAP, border=None)
    ws.merge_cells(f"A2:{width_to}2")
    ws.row_dimensions[2].height = 40
    ws.sheet_view.showGridLines = False


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


q = lambda ws: f"'{ws.title}'!"
blank0 = lambda e: f'IFERROR(1/(1/({e})),"")'          # "" for 0 or error


# ------------------------------------------------------------------ paste areas
class Area:
    """A yellow paste area. col(f) -> whole column of field f inside the pasted block (header rows included;
    criteria-based formulas ignore them)."""

    def __init__(self, ws, col, name, fields, keys, cases):
        self.ws, self.c0 = ws, col
        a, b = L(col), L(col + PCOLS - 1)
        self.rng = f"{q(ws)}${a}${P0}:${b}${P0 + PROWS - 1}"
        ws.merge_cells(f"{a}3:{b}3")
        put(ws, f"{a}3", f"PASTE ETABS TABLE:  {name}", F_SEC, FL_PASTEHDR, align=Alignment(vertical="center"))
        ws.row_dimensions[3].height = 20
        conds = ["+".join(f'COUNTIF(${a}${P0 + i}:${b}${P0 + i},"{k}")' for k in keys) for i in range(4)]
        hf = '""'
        for i in reversed(range(4)):
            hf = f"IF({conds[i]}>0,{i + 1},{hf})"
        put(ws, f"{a}4", "Header in row", F_BOLD, FL_KEY)
        put(ws, f"{L(col + 1)}4", "=" + hf, F_BOLD, align=MID)
        self.H = f"{q(ws)}${L(col + 1)}$4"
        put(ws, f"{L(col + 2)}4", "Status", F_BOLD, FL_KEY)
        ws.merge_cells(f"{L(col + 3)}4:{L(col + 8)}4")
        put(ws, f"{L(col + 9)}4", "Load cases / combinations to include:", F_NOTE, border=None)
        put(ws, f"{L(col + 14)}4", cases, Font(name=FONT, size=9, bold=True, color="7F6000"), border=None)
        for r, lab in ((5, "Needed column"), (6, "Found in column"), (7, "Check")):
            put(ws, f"{a}{r}", lab, F_BOLD, FL_KEY)
        # helper: position of each needed column inside the pasted block (used by all formulas), small grey cells
        hc = col + 20
        put(ws, f"{L(hc)}5", "helper – position in the pasted block (used by the formulas):", Font(name=FONT, size=8, color="A6A6A6"), border=None)
        self.colref = {}
        for i, (f, alts) in enumerate(fields):
            c, h = L(col + 1 + i), L(hc + i)
            put(ws, f"{c}5", f, Font(name=FONT, size=9, bold=True), FL_KEY, align=CENTER)
            m = '""'
            for alt in reversed([f] + alts):
                m = f'IFERROR(MATCH("{alt}",INDEX({self.rng},{self.H},0),0),{m})'
            put(ws, f"{h}6", f'=IF({self.H}="","",{m})', Font(name=FONT, size=8, color="A6A6A6"), align=MID, border=None)
            put(ws, f"{c}6", f'=IF({h}6="","",SUBSTITUTE(ADDRESS(1,COLUMN(${a}${P0})+{h}6-1,4),"1",""))', F_BOLD, align=MID)
            put(ws, f"{c}7", f'=IF({self.H}="","",IF({h}6="","MISSING","OK"))', Font(name=FONT, size=9), align=MID)
            self.colref[f] = f"{q(ws)}${h}$6"
        n = len(fields)
        status_cf(ws, f"{L(col + 1)}7:{L(col + n)}7")
        put(ws, f"{L(col + 3)}4", f'=IF({self.H}="","EMPTY – paste the table",IF(COUNTIF({L(col + 1)}7:{L(col + n)}7,"MISSING")>0,'
                                  f'"MISSING COLUMNS – see row 7","OK – "&COUNT(INDEX({self.rng},0,{self.colref.get(keys[0], self.colref[fields[-1][0]])}))&" data rows"))',
            F_BOLD, align=MID)
        status_cf(ws, f"{L(col + 3)}4")
        self.status = f"{q(ws)}${L(col + 3)}$4"
        ws.merge_cells(f"{a}8:{b}8")
        put(ws, f"{a}8", f"▼ Click cell {a}{P0} and paste the whole table INCLUDING its header row. If the new table is "
                         f"shorter than the old one, delete the old rows first.", Font(name=FONT, size=9, bold=True, color="7F6000"),
            FL_PASTE, align=Alignment(vertical="center"))
        ws[f"{a}{P0}"].fill = FILL("FFFF00")
        for j in range(PCOLS):
            ws.column_dimensions[L(col + j)].width = 11
        ws.column_dimensions[L(col - 1)].width = 3

    def col(self, f):
        return f"INDEX({self.rng},0,{self.colref[f]})"

    def at(self, f, r):                 # one cell of field f at pasted row r
        return f"INDEX({self.rng},{r},{self.colref[f]})"


def crit(area, pairs):
    return ",".join(f"{area.col(f)},{v}" for f, v in pairs)


def maxifs(area, field, pairs):
    return f"_xlfn.MAXIFS({area.col(field)},{crit(area, pairs)})"


def maxabs(area, field, pairs):
    c = crit(area, pairs)
    return f"MAX(ABS(_xlfn.MAXIFS({area.col(field)},{c})),ABS(_xlfn.MINIFS({area.col(field)},{c})))"


def next_area(i):
    return PASTE_COL + i * (PCOLS + GAP)


# ================================================================== workbook
wb = openpyxl.Workbook()
HOW = wb.active
HOW.title = "How_to_use"
SUM = wb.create_sheet("Summary")
I = wb.create_sheet("Inputs")
S1 = wb.create_sheet("1_Design_Base_Shear")
S2 = wb.create_sheet("2_Drift_Base_Shear")
S3 = wb.create_sheet("3_Torsion")
S4 = wb.create_sheet("4_Story_Drift")
S5 = wb.create_sheet("5_Vertical_Irreg")
S6 = wb.create_sheet("6_Plan_Irreg_Procedure")
S7 = wb.create_sheet("7_P-Delta")
S8 = wb.create_sheet("8_RS_Scaling")
for ws, color in ((HOW, NAVY), (SUM, NAVY), (I, "FFC000")):
    ws.sheet_properties.tabColor = color

# ------------------------------------------------------------------ Inputs
S_ = "section"
SPEC = [
    (S_, "1. Seismic parameters (Define > Load Patterns > EQX > Modify Lateral Load)"),
    ("Seismic zone factor Z", 0.4, None, "Table 208-3 (Zone 4 = 0.40)", None),
    ("Seismic Zone 4? (Y/N)", "Y", None, "Eq. 208-11 minimum and 1.3·Ta cap", '"Y,N"'),
    ("Soil profile type", "SD", None, "SA … SF (Table 208-2)", None),
    ("Near-source factor Na", 1.0, None, "Table 208-4", None),
    ("Near-source factor Nv", 1.0, None, "Table 208-5", None),
    ("Seismic coefficient Ca", 0.44, None, "Table 208-7 (includes Na)", None),
    ("Seismic coefficient Cv", 0.64, None, "Table 208-8 (includes Nv)", None),
    ("Importance factor I", 1.0, None, "Table 208-1", None),
    ("Response modification R", 5.5, None, "Table 208-11", None),
    ("Ct for Method A period (SI)", 0.0488, None, "0.0853 steel MRF, 0.0731 RC MRF/EBF, 0.0488 others", None),
    ("Method B cap on Ta", "=CAP", "× Ta", "1.3 in Zone 4, 1.4 otherwise – design only", None),
    ("g", 9.81, "m/s²", None, None),
    (S_, "2. Building"),
    ("Top story for hn and W (blank = top of Story Definitions)", None, None, "ETABS Auto Seismic \"Top Story\"", None),
    ("Base story (its mass is excluded; blank = none)", None, None, "ETABS Auto Seismic \"Bottom Story\"", None),
    ("Top story of the DRIFT pattern (blank = same as above)", None, None, "EQX_DRIFT \"Top Story\" – drift base shear (sheet 2) and drift checks (sheet 4)", None),
    ("Base story of the DRIFT pattern (blank = same as above)", None, None, "EQX_DRIFT \"Bottom Story\"", None),
    ("hn override (optional)", None, "m", "Blank = Top Story elevation − Base Story elevation", None),
    ("Same structural system throughout height? (Y/N)", "Y", None, "Dynamic-analysis trigger", '"Y,N"'),
    ("Static procedure height limit", 75, "m", "NSCP 75 m", None),
    (S_, "3. Load cases – DESIGN"),
    ("Modal case", "MODAL", None, None, None),
    ("Static seismic X (design)", "EQX", None, "ELF design case", None),
    ("Static seismic Y (design)", "EQY", None, None, None),
    ("RS load case X (unscaled)", "SPECX", None, "RS LOAD CASE (I·g/R); scaling is done in combinations", None),
    ("RS load case Y (unscaled)", "SPECY", None, None, None),
    ("RS design combination", "_SCALED_SPECXY", None, "Combination that scales the RS load cases for design", None),
    (S_, "4. Load cases – DRIFT"),
    ("Static drift case X", "EQX_DRIFT", None, "ELF drift case", None),
    ("Static drift case Y", "EQY_DRIFT", None, None, None),
    ("Static drift cases include 0.7R? (Y/N)", "Y", None, "Y = load-case factor is 0.7R (drifts are Δm)", '"Y,N"'),
    ("RS drift combination X", "_SCALED_SPECX_DRIFT", None, "RS load case × 0.7R × scaling", None),
    ("RS drift combination Y", "_SCALED_SPECY_DRIFT", None, None, None),
    ("RS drift combinations include 0.7R? (Y/N)", "Y", None, None, '"Y,N"'),
    ("Apply Eq. 208-11 (Zone 4 minimum) to the drift base shear? (Y/N)", "N", None,
     "Default N = not applied; set Y to apply (Sec. 208.5.10.3 expressly waives only Eq. 208-10)", '"Y,N"'),
    (S_, "5. Torsion"),
    ("Accidental eccentricity ratio used — X", 0.05, None, "ETABS EQX eccentricity ratio", None),
    ("Accidental eccentricity ratio used — Y", 0.05, None, None, None),
    (S_, "6. Response spectrum scaling"),
    ("Static V used for RS scaling (ETABS / HAND)", "ETABS", None, "Design and drift scaling: ETABS = base reactions (drift ÷ 0.7R); HAND = sheet 1 / sheet 2 hand calc", '"ETABS,HAND"'),
    ("Site-specific spectrum used? (Y/N)", "N", None, "Code minimum 80% instead of 90% (regular)", '"Y,N"'),
    ("Minimum fraction – design scaling (CODE / 1.00 / 0.90 / 0.80)", "CODE", None, "CODE = 90% regular, 100% irregular, 80% site-specific; or pick 1.00 / 0.90 / 0.80", '"CODE,1.00,0.90,0.80"'),
    ("Minimum fraction – drift scaling (CODE / 1.00 / 0.90 / 0.80)", "CODE", None, None, '"CODE,1.00,0.90,0.80"'),
    ("Allow scaling DOWN to the minimum? (Y/N)", "N", None, None, '"Y,N"'),
    ("Factor on RS X in the design combination (blank = from pasted table)", None, None, "Override only if not pasted on sheet 8", None),
    ("Factor on RS Y in the design combination (blank = from pasted table)", None, None, None, None),
    ("Factor on RS X in RS drift combination X (blank = from pasted table)", None, None, "Includes 0.7R", None),
    ("Factor on RS Y in RS drift combination Y (blank = from pasted table)", None, None, None, None),
    (S_, "7. Tolerance and P-Delta gravity cases"),
    ("Tolerance ETABS vs hand calc", 0.02, None, None, None),
] + [(f"Gravity case {i} for P-Delta  /  factor", n, f, "Unfactored dead + floor live (roof live factor 0)" if i == 1 else None, None)
     for i, (n, f) in enumerate([("DEAD", 1), ("SDL", 1), ("LIVE", 1), (None, None), (None, None), (None, None)], start=1)]

widths(I, {"A": 66, "B": 22, "C": 9, "D": 70})
put(I, "A1", "Inputs", F_TITLE, border=None)
put(I, "A2", "Yellow cells are yours to fill / confirm. Case and combination names must match ETABS exactly.", F_NOTE, border=None)
header(I, 4, ["Item", "Value", "Unit", "Note"])
INP = {}
r = 5
for sp in SPEC:
    if sp[0] == S_:
        r += 1 if r > 5 else 0
        I.merge_cells(f"A{r}:D{r}")
        put(I, f"A{r}", sp[1], Font(name=FONT, bold=True, size=11, color=NAVY), FL_SUB)
        r += 1
        continue
    lab, val, unit, note, opts = sp
    INP[lab] = r
    put(I, f"A{r}", lab)
    put(I, f"B{r}", val, F_MAN, FL_MAN, align=MID)
    put(I, f"C{r}", unit, align=MID)
    put(I, f"D{r}", note, F_NOTE)
    if opts:
        dv(I, [f"B{r}"], opts)
    r += 1
inp = lambda lab, col="B": f"Inputs!${col}${INP[lab]}"
I[f"B{INP['Method B cap on Ta']}"] = f'=IF({inp("Seismic Zone 4? (Y/N)")}="Y",1.3,1.4)'
I[f"B{INP['Method B cap on Ta']}"].fill = PatternFill()
Z, ZONE4, NA, NV = inp("Seismic zone factor Z"), inp("Seismic Zone 4? (Y/N)"), inp("Near-source factor Na"), inp("Near-source factor Nv")
CA, CV, IMP, R_ = inp("Seismic coefficient Ca"), inp("Seismic coefficient Cv"), inp("Importance factor I"), inp("Response modification R")
CT, CAP, G = inp("Ct for Method A period (SI)"), inp("Method B cap on Ta"), inp("g")
TOL = inp("Tolerance ETABS vs hand calc")
EQX, EQY = inp("Static seismic X (design)"), inp("Static seismic Y (design)")
DX, DY = inp("Static drift case X"), inp("Static drift case Y")
RSX, RSY = inp("RS load case X (unscaled)"), inp("RS load case Y (unscaled)")
RDX, RDY = inp("RS drift combination X"), inp("RS drift combination Y")
DR07, RDR07 = inp("Static drift cases include 0.7R? (Y/N)"), inp("RS drift combinations include 0.7R? (Y/N)")
MODAL = inp("Modal case")

# ================================================================== 1 Design base shear (+ periods, stories)
ws = S1
title(ws, "Design Base Shear — periods, modal participation and static design base shear",
      "Paste the four ETABS tables in the yellow areas to the right (from column T): Story Definitions, Mass Summary by Story, "
      "Modal Participating Mass Ratios and Base Reactions. Set ETABS units to kN, m before copying. NSCP 2015 Sec. 208.5.2: "
      "T = min(T_B, cap·Ta); V = Cv·I·W/(R·T) within Eq. 208-9 to 208-11.")
widths(ws, {"A": 46, "B": 16, "C": 16, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 14, "J": 10})
SD = Area(ws, next_area(0), "Story Definitions", [("Story", ["Name"]), ("Height", [])], ["Height"], "—")
MS = Area(ws, next_area(1), "Mass Summary by Story", [("Story", []), ("UX", ["Mass X", "MassX"])], ["UX", "Mass X"], "—")
MO = Area(ws, next_area(2), "Modal Participating Mass Ratios",
          [("Case", []), ("Mode", []), ("Period", []), ("UX", []), ("UY", []), ("RZ", []), ("Sum UX", ["SumUX"]), ("Sum UY", ["SumUY"])],
          ["Period"], "modal case")
BR = Area(ws, next_area(3), "Base Reactions", [("Output Case", ["OutputCase"]), ("FX", []), ("FY", [])], ["FX"],
          "EQX, EQY, EQX_DRIFT, EQY_DRIFT, SPECX, SPECY, the RS design and RS drift combinations")

# stories table (rows SR0 .. SR0+NS-1)
SR0 = 42
banner(ws, SR0 - 3, "C. STORIES (from Story Definitions and Mass Summary; top to bottom)", "A", "H")
header(ws, SR0 - 2, ["Story", "Height (m)", "Elevation (m)", "Mass (t)", "Weight (kN)", "In seismic range\n(W, hn)", "Include in\nchecks (Y/N)",
                    "In DRIFT\nrange"])
put(ws, f"A{SR0 - 1}", "Stories with Include = N are skipped in every check (yellow – you can change it).", F_NOTE, border=None)
put(ws, f"I{SR0 - 2}", "First data row", F_NOTE, FL_KEY)
put(ws, f"J{SR0 - 2}", f'=IF({SD.H}="","",IF(ISNUMBER({SD.at("Height", SD.H + "+1")}),{SD.H}+1,{SD.H}+2))', align=MID)
DSTART = f"$J${SR0 - 2}"
put(ws, f"I{SR0 - 1}", "Height factor", F_NOTE, FL_KEY)
put(ws, f"J{SR0 - 1}", f'=IF({DSTART}="",1,IF({DSTART}={SD.H}+2,IF(LOWER({SD.at("Height", SD.H + "+1")}&"")="mm",0.001,1),1))', align=MID)
put(ws, f"I{SR0}", "Mass factor", F_NOTE, FL_KEY)
mu = f'LOWER({MS.at("UX", MS.H + "+1")}&"")'
put(ws, f"J{SR0}", f'=IF({MS.H}="",1,IF({mu}="kg",0.001,IF(ISNUMBER(SEARCH("tonf",{mu})),9.80665,1)))', align=MID)
put(ws, f"I{SR0 + 1}", "No. of stories", F_NOTE, FL_KEY)
put(ws, f"J{SR0 + 1}", f'=COUNTIF($A${SR0}:$A${SR0 + NS - 1},"?*")', align=MID)
put(ws, f"I{SR0 + 2}", "Top story #", F_NOTE, FL_KEY)
TOP = inp("Top story for hn and W (blank = top of Story Definitions)")
BASE = inp("Base story (its mass is excluded; blank = none)")
put(ws, f"J{SR0 + 2}", f'=IF({TOP}="",1,IFERROR(MATCH({TOP},$A${SR0}:$A${SR0 + NS - 1},0),1))', align=MID)
put(ws, f"I{SR0 + 3}", "Base story #", F_NOTE, FL_KEY)
put(ws, f"J{SR0 + 3}", f'=IF({BASE}="",$J${SR0 + 1}+1,IFERROR(MATCH({BASE},$A${SR0}:$A${SR0 + NS - 1},0),$J${SR0 + 1}+1))', align=MID)
DTOP = inp("Top story of the DRIFT pattern (blank = same as above)")
DBASE = inp("Base story of the DRIFT pattern (blank = same as above)")
put(ws, f"I{SR0 + 4}", "Drift top #", F_NOTE, FL_KEY)
put(ws, f"J{SR0 + 4}", f'=IF({DTOP}="",$J${SR0 + 2},IFERROR(MATCH({DTOP},$A${SR0}:$A${SR0 + NS - 1},0),$J${SR0 + 2}))', align=MID)
put(ws, f"I{SR0 + 5}", "Drift base #", F_NOTE, FL_KEY)
put(ws, f"J{SR0 + 5}", f'=IF({DBASE}="",$J${SR0 + 3},IFERROR(MATCH({DBASE},$A${SR0}:$A${SR0 + NS - 1},0),$J${SR0 + 3}))', align=MID)
for k in range(NS):
    rr = SR0 + k
    put(ws, f"H{rr}", f'=IF(A{rr}="","",IF(AND({k + 1}>=$J${SR0 + 4},{k + 1}<$J${SR0 + 5}),"Y","N"))', align=MID)
    put(ws, f"A{rr}", f'=IF({DSTART}="","",IFERROR({SD.at("Story", f"{DSTART}+{k}")}&"",""))', align=Alignment(horizontal="left"))
    put(ws, f"B{rr}", f'=IF(A{rr}="","",N({SD.at("Height", f"{DSTART}+{k}")})*$J${SR0 - 1})', fmt="0.000", align=MID)
    put(ws, f"C{rr}", f'=IF(A{rr}="","",SUM(B{rr}:B${SR0 + NS - 1}))', fmt="0.000", align=MID)
    put(ws, f"D{rr}", f'=IF(A{rr}="","",$J${SR0}*SUMIFS({MS.col("UX")},{MS.col("Story")},A{rr}))', fmt="#,##0.0", align=MID)
    put(ws, f"E{rr}", f'=IF(A{rr}="","",D{rr}*{G})', fmt="#,##0", align=MID)
    put(ws, f"F{rr}", f'=IF(A{rr}="","",IF(AND({k + 1}>=$J${SR0 + 2},{k + 1}<$J${SR0 + 3}),"Y","N"))', align=MID)
    put(ws, f"G{rr}", f'=IF(A{rr}="","",F{rr})', F_MAN, FL_MAN, align=MID)
dv(ws, [f"G{SR0 + k}" for k in range(NS)])
ST = lambda k: f"{q(S1)}$A${SR0 + k}"          # story name k (0 = top)
INC = lambda k: f"{q(S1)}$G${SR0 + k}"         # include Y/N
DRIFT_INC = lambda k: f'IF(AND({q(S1)}$G${SR0 + k}="Y",{q(S1)}$H${SR0 + k}="Y"),"Y","N")'   # drift checks: included and in drift range
STORY_RNG = f"{q(S1)}$A${SR0}:$A${SR0 + NS - 1}"

# A. periods and modal
banner(ws, 4, "A. PERIODS AND MODAL PARTICIPATION")
header(ws, 5, ["Item", "X", "Y", "Unit", "Note"])
ux_max = lambda d: f"_xlfn.MAXIFS({MO.col('U' + d)},{MO.col('Case')},{MODAL})"
rows_a = [
    ("Fundamental period T_B (mode with the largest UX / UY)",
     lambda d: f'=IFERROR(INDEX({MO.col("Period")},MATCH({ux_max(d)},{MO.col("U" + d)},0)),"")', "0.000", "s", "Method B"),
    ("Mode number", lambda d: f'=IFERROR(INDEX({MO.col("Mode")},MATCH({ux_max(d)},{MO.col("U" + d)},0)),"")', "0", None, None),
    ("Cumulative mass participation", lambda d: "=" + blank0(f"_xlfn.MAXIFS({MO.col('Sum U' + d)},{MO.col('Case')},{MODAL})"), "0.0%", None, "Sum UX / Sum UY"),
    ("Check — mass participation ≥ 90%", lambda d: f'=IF(B8="","MISSING DATA",IF(B8>=0.9,"OK","FAIL – add modes"))'.replace("B8", ("B" if d == "X" else "C") + "8"), None, None, None),
]


def mode_char(m):
    s = lambda c: f'SUMIFS({MO.col(c)},{MO.col("Case")},{MODAL},{MO.col("Mode")},{m})'
    return (f'=IF(MAX({s("UX")},{s("UY")},{s("RZ")})=0,"",IF({s("RZ")}>=MAX({s("UX")},{s("UY")}),"Torsion",IF({s("UX")}>={s("UY")},"X","Y")))')


rows_a.append(("Dominant direction (X col = mode 1, Y col = mode 2)", lambda d: mode_char(1 if d == "X" else 2), None, None, None))
rows_a.append(("Check — first modes translational", lambda d: f'=IF({"B" if d == "X" else "C"}10="","MISSING DATA",IF({"B" if d == "X" else "C"}10="Torsion","WARN – mode {1 if d == "X" else 2} torsional","OK"))', None, None, None))
for k, (lab, fn, fmt, unit, note) in enumerate(rows_a):
    rr = 6 + k
    put(ws, f"A{rr}", lab, F_BOLD if lab.startswith("Check") else F_TXT, FL_KEY if lab.startswith("Check") else None)
    put(ws, f"B{rr}", fn("X"), fmt=fmt, align=MID)
    put(ws, f"C{rr}", fn("Y"), fmt=fmt, align=MID)
    put(ws, f"D{rr}", unit, align=MID)
    put(ws, f"E{rr}", note, F_NOTE)
status_cf(ws, "B9:C9")
status_cf(ws, "B11:C11")
TBX, TBY = f"{q(S1)}$B$6", f"{q(S1)}$C$6"

# B. design base shear
banner(ws, 14, "B. STATIC DESIGN BASE SHEAR (Sec. 208.5.2)")
header(ws, 15, ["Item", "X", "Y", "Unit", "Reference"])
W = f"SUMIFS($E${SR0}:$E${SR0 + NS - 1},$F${SR0}:$F${SR0 + NS - 1},\"Y\")"
HN = (f'IF({inp("hn override (optional)")}<>"",{inp("hn override (optional)")},N(INDEX($C${SR0}:$C${SR0 + NS - 1},$J${SR0 + 2}))'
      f'-IF($J${SR0 + 3}>$J${SR0 + 1},0,N(INDEX($C${SR0}:$C${SR0 + NS - 1},$J${SR0 + 3}))))')
rows_b = [  # label, X formula (use {c} for own column, {T} for T_B ref), fmt, unit, ref
    ("hn (Top Story to Base Story)", "=" + HN, "0.00", "m", "Stories table below"),
    ("Ta = Ct·hn^0.75 (Method A)", f"={CT}*{{c}}16^0.75", "0.000", "s", "Eq. 208-12"),
    ("Cap = factor × Ta", f"={CAP}*{{c}}17", "0.000", "s", "Method B limit"),
    ("T_B (Method B, modal)", "={T}", "0.000", "s", "Table A"),
    ("T used for DESIGN = min(T_B, cap)", '=IF({c}19="","",MIN({c}19,{c}18))', "0.000", "s", None),
    ("Cap governs?", '=IF({c}19="","",IF({c}19>{c}18,"INFO – T capped","NO"))', None, None, None),
    ("Seismic weight W", "=" + W, "#,##0", "kN", "Σ weight of stories in the seismic range"),
    ("V = Cv·I·W/(R·T)", f'=IF({{c}}20="","",{CV}*{IMP}*{{c}}22/({R_}*{{c}}20))', "#,##0", "kN", "Eq. 208-8"),
    ("Vmax = 2.5·Ca·I·W/R", f"=2.5*{CA}*{IMP}*{{c}}22/{R_}", "#,##0", "kN", "Eq. 208-9"),
    ("Vmin = 0.11·Ca·I·W", f"=0.11*{CA}*{IMP}*{{c}}22", "#,##0", "kN", "Eq. 208-10"),
    ("Vmin (Zone 4) = 0.8·Z·Nv·I·W/R", f'=IF({ZONE4}="Y",0.8*{Z}*{NV}*{IMP}*{{c}}22/{R_},0)', "#,##0", "kN", "Eq. 208-11"),
    ("V DESIGN (static)", '=IF({c}23="","",MAX(MIN({c}23,{c}24),{c}25,{c}26))', "#,##0", "kN", "Governing"),
    ("Governing equation", '=IF({c}27="","",IF({c}27={c}26,"208-11 (Zone 4 min)",IF({c}27={c}25,"208-10 (min)",IF({c}27={c}24,"208-9 (max)","208-8"))))', None, None, None),
    ("Cs = V/W", '=IF({c}27="","",{c}27/{c}22)', "0.0000", None, None),
    ("ETABS base reaction of the design case", "={E}", "#,##0", "kN", "Base Reactions: FX of EQX / FY of EQY"),
    ("ETABS / hand calc", '=IF(OR({c}30="",{c}27=""),"",{c}30/{c}27)', "0.000", None, None),
    ("Check — design base shear", f'=IF({{c}}31="","MISSING DATA",IF(ABS({{c}}31-1)<={TOL},"OK","CHECK – ETABS differs from hand calc"))', None, None, None),
]
for k, (lab, f, fmt, unit, ref) in enumerate(rows_b):
    rr = 16 + k
    key = lab.startswith(("V DESIGN", "Check", "T used"))
    put(ws, f"A{rr}", lab, F_BOLD if key else F_TXT, FL_KEY if key else None)
    for c, d, T, comp, case in (("B", "X", TBX, "FX", EQX), ("C", "Y", TBY, "FY", EQY)):
        E = blank0(maxabs(BR, comp, [("Output Case", case)]))
        put(ws, f"{c}{rr}", f.format(c=c, T=T, E=E), F_BOLD if key else F_TXT, fmt=fmt, align=MID)
    put(ws, f"D{rr}", unit, align=MID)
    put(ws, f"E{rr}", ref, F_NOTE)
status_cf(ws, "B21:C21")
status_cf(ws, "B32:C32")

# ================================================================== 2 Drift base shear
ws = S2
title(ws, "Drift Base Shear — static base shear used for drift (T not capped, Eq. 208-10 not applied)",
      "Uses the tables pasted on sheet 1 (no paste here). NSCP 2015 Sec. 208.5.10.3: for drift, T = T_B without the cap and "
      "Eq. 208-10 (0.11·Ca·I·W) may be disregarded. Eq. 208-11 (Zone 4) is not applied by default – set Y on Inputs to apply it.", "E")
widths(ws, {"A": 46, "B": 16, "C": 16, "D": 10, "E": 46})
banner(ws, 4, "STATIC DRIFT BASE SHEAR")
header(ws, 5, ["Item", "X", "Y", "Unit", "Reference"])
s1 = q(S1)
A208 = inp("Apply Eq. 208-11 (Zone 4 minimum) to the drift base shear? (Y/N)")
rows_2 = [
    ("T_B (Method B, modal)", "={s1}{c}19", "0.000", "s", "Sheet 1"),
    ("Cap = factor × Ta (NOT applied for drift)", "={s1}{c}18", "0.000", "s", "Shown for information"),
    ("T used for DRIFT = T_B (no cap)", '=IF({c}6="","",{c}6)', "0.000", "s", "Sec. 208.5.10.3"),
    ("Seismic weight W (DRIFT pattern range)", f"=SUMIFS({{s1}}$E${SR0}:$E${SR0 + NS - 1},{{s1}}$H${SR0}:$H${SR0 + NS - 1},\"Y\")", "#,##0", "kN",
     "Σ weight of the stories in the drift pattern range (sheet 1, column H)"),
    ("V = Cv·I·W/(R·T)", f'=IF({{c}}8="","",{CV}*{IMP}*{{c}}9/({R_}*{{c}}8))', "#,##0", "kN", "Eq. 208-8"),
    ("Vmax = 2.5·Ca·I·W/R", f"=2.5*{CA}*{IMP}*{{c}}9/{R_}", "#,##0", "kN", "Eq. 208-9 – applies"),
    ("Vmin = 0.11·Ca·I·W – NOT applied for drift", f"=0.11*{CA}*{IMP}*{{c}}9", "#,##0", "kN", "Eq. 208-10 – waived (shown only)"),
    ("Vmin (Zone 4) = 0.8·Z·Nv·I·W/R", f'=IF(AND({ZONE4}="Y",{A208}="Y"),0.8*{Z}*{NV}*{IMP}*{{c}}9/{R_},0)', "#,##0", "kN", "Eq. 208-11 – applies (switch on Inputs)"),
    ("V DRIFT (static)", '=IF({c}10="","",MAX(MIN({c}10,{c}11),{c}13))', "#,##0", "kN", "max( min(208-8, 208-9), 208-11 )"),
    ("Governing equation", '=IF({c}14="","",IF(AND({c}13>0,{c}14={c}13),"208-11 (Zone 4 min)",IF({c}14={c}11,"208-9 (max)","208-8")))', None, None, None),
    ("ETABS base reaction of the drift case (as analysed)", "={E}", "#,##0", "kN", "Base Reactions (sheet 1): FX of EQX_DRIFT / FY of EQY_DRIFT"),
    ("Load-case factor in the drift case", f'=IF({DR07}="Y",0.7*{R_},1)', "0.000", None, "0.7R if the drift cases include 0.7R"),
    ("ETABS drift base shear ÷ factor", '=IF(OR({c}16="",N({c}17)=0),"",{c}16/{c}17)', "#,##0", "kN", None),
    ("ETABS / hand calc", '=IF(OR({c}18="",{c}14=""),"",{c}18/{c}14)', "0.000", None, None),
    ("Check — drift base shear", f'=IF({{c}}19="","MISSING DATA",IF(ABS({{c}}19-1)<={TOL},"OK","CHECK – ETABS differs from hand calc"))', None, None, None),
]
for k, (lab, f, fmt, unit, ref) in enumerate(rows_2):
    rr = 6 + k
    key = lab.startswith(("V DRIFT", "Check", "T used"))
    put(ws, f"A{rr}", lab, F_BOLD if key else F_TXT, FL_KEY if key else None)
    for c, comp, case in (("B", "FX", DX), ("C", "FY", DY)):
        E = blank0(maxabs(BR, comp, [("Output Case", case)]))
        put(ws, f"{c}{rr}", f.format(c=c, s1=s1, E=E), F_BOLD if key else F_TXT, fmt=fmt, align=MID)
    put(ws, f"D{rr}", unit, align=MID)
    put(ws, f"E{rr}", ref, F_NOTE)
status_cf(ws, "B20:C20")


# ================================================================== story-table helper
def story_cols(ws, r0, drift=False):
    for k in range(NS):
        put(ws, f"A{r0 + k}", f"={ST(k)}&\"\"", align=Alignment(horizontal="left"))
        put(ws, f"B{r0 + k}", f'=IF(A{r0 + k}="","",{DRIFT_INC(k) if drift else INC(k)})', align=MID)
    ws.conditional_formatting.add(f"A{r0}:N{r0 + NS - 1}", Rule(type="expression", formula=[f'$B{r0}="N"'], dxf=GREY_DXF))


# ================================================================== 3 Torsion
ws = S3
title(ws, "Torsional irregularity (Plan Type 1) and accidental eccentricity",
      "Paste Story Max Over Avg Drifts and Story Max Over Avg Displacements (design cases EQX / EQY with ±eccentricity). "
      "Type 1 if max drift / average drift > 1.2 (all eccentricity steps). Ax = (δmax / 1.2·δavg)², 1 ≤ Ax ≤ 3; required "
      "eccentricity ratio = 0.05·Ax (ETABS does not apply Ax for UBC / NSCP).")
widths(ws, {"A": 46, "B": 10, "C": 12, "D": 12, "E": 12, "F": 10, "G": 12, "H": 12, "I": 12, "J": 10})
MAD = Area(ws, next_area(0), "Story Max Over Avg Drifts", [("Story", []), ("Output Case", ["OutputCase"]), ("Direction", []), ("Ratio", [])],
           ["Ratio"], "EQX, EQY (with eccentricity steps)")
MDP = Area(ws, next_area(1), "Story Max Over Avg Displacements", [("Story", []), ("Output Case", ["OutputCase"]), ("Direction", []), ("Ratio", [])],
           ["Ratio"], "EQX, EQY (with eccentricity steps)")
banner(ws, 4, "RESULTS")
header(ws, 5, ["Item", "X", "Y", "", "Note"])
T0 = 18
rng = lambda c: f"{c}{T0}:{c}{T0 + NS - 1}"
rows_3 = [
    ("Max drift ratio (max / avg) – included stories", lambda c: f'=IF(COUNT({rng(c)})=0,"",MAX({rng(c)}))', "0.000"),
    ("Torsional irregularity Type 1 (ratio > 1.2)", lambda c: f'=IF({{x}}6="","MISSING DATA",IF({{x}}6>1.2,"YES – Type 1","NO"))', None),
    ("Max displacement ratio δmax / δavg", lambda c: f'=IF(COUNT({rng(c)})=0,"",MAX({rng(c)}))', "0.000"),
    ("Max Ax = (δmax / 1.2·δavg)²", lambda c: f'=IF(COUNT({rng(c)})=0,"",MAX({rng(c)}))', "0.000"),
    ("Required eccentricity ratio = 0.05·Ax", lambda c: '=IF({x}9="","",0.05*{x}9)', "0.000"),
    ("Eccentricity ratio used in ETABS (Inputs)", None, "0.000"),
    ("Check — accidental eccentricity", lambda c: '=IF({x}7="NO","OK – Ax = 1 (no Type 1)",IF({x}10="","MISSING DATA",IF({x}11>={x}10-0.0005,"OK","FAIL – increase ecc. to "&TEXT({x}10,"0.000"))))', None),
]
src_col = {0: ("C", "G"), 2: ("E", "I"), 3: ("F", "J")}
for k, (lab, fn, fmt) in enumerate(rows_3):
    rr = 6 + k
    key = lab.startswith(("Torsional", "Check"))
    put(ws, f"A{rr}", lab, F_BOLD if key else F_TXT, FL_KEY if key else None)
    for j, x in enumerate("BC"):
        if k == 5:
            f = "=" + inp("Accidental eccentricity ratio used — " + ("X" if j == 0 else "Y"))
        else:
            f = fn(src_col.get(k, ("C", "G"))[j]).replace("{x}", x).replace("{{x}}", x)
        put(ws, f"{x}{rr}", f, F_BOLD if key else F_TXT, fmt=fmt, align=MID)
status_cf(ws, "B7:C7")
status_cf(ws, "B12:C12")
banner(ws, T0 - 3, "STORY TABLE", "A", "J")
header(ws, T0 - 1, ["Story", "Include", "X: drift\nmax/avg", "X: Type 1?\n(> 1.2)", "X: displ.\nδmax/δavg", "X: Ax", "Y: drift\nmax/avg",
                    "Y: Type 1?\n(> 1.2)", "Y: displ.\nδmax/δavg", "Y: Ax"])
story_cols(ws, T0)
for k in range(NS):
    rr = T0 + k
    for c0, case, d in (("C", EQX, "X"), ("G", EQY, "Y")):
        c1, c2, c3 = (L(openpyxl.utils.column_index_from_string(c0) + i) for i in (1, 2, 3))
        ok = f'OR($A{rr}="",$B{rr}<>"Y")'
        put(ws, f"{c0}{rr}", f'=IF({ok},"",{blank0(maxifs(MAD, "Ratio", [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", chr(34) + d + chr(34))]))})',
            fmt="0.000", align=MID)
        put(ws, f"{c1}{rr}", f'=IF($B{rr}="N","excl.",IF({c0}{rr}="","",IF({c0}{rr}>1.2,"YES","NO")))', align=MID)
        put(ws, f"{c2}{rr}", f'=IF({ok},"",{blank0(maxifs(MDP, "Ratio", [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", chr(34) + d + chr(34))]))})',
            fmt="0.000", align=MID)
        put(ws, f"{c3}{rr}", f'=IF({c2}{rr}="","",MIN(3,MAX(1,({c2}{rr}/1.2)^2)))', fmt="0.000", align=MID)
for c in "DH":
    status_cf(ws, f"{c}{T0}:{c}{T0 + NS - 1}")

# ================================================================== 4 Story drift
ws = S4
title(ws, "Story drift — ELF drift cases and RS drift combinations",
      "Paste Story Drifts with the design cases (EQX, EQY), the drift cases (EQX_DRIFT, EQY_DRIFT) and the RS drift combinations. "
      "ETABS Drift = max inter-story drift ratio of the story. Δm/h = drift × factor (1 if the case already includes 0.7R, else 0.7R). "
      "Limit (Sec. 208.5.10): 0.025 if T < 0.7 s, else 0.020. DCR = Δm/h ÷ limit. Each case is checked in its own direction.", "N")
widths(ws, {"A": 46, "B": 9, **{L(i): 11 for i in range(3, 15)}})
SDR = Area(ws, next_area(0), "Story Drifts", [("Story", []), ("Output Case", ["OutputCase"]), ("Direction", []), ("Drift", []), ("Step Number", ["StepNumber"])],
           ["Drift"], "EQX, EQY, EQX_DRIFT, EQY_DRIFT, RS drift combinations")
banner(ws, 4, "RESULTS", "A", "E")
header(ws, 5, ["Item", "X", "Y", "", "Note"])
D0 = 20
rng4 = lambda c: f"{c}{D0}:{c}{D0 + NS - 1}"
rows_4 = [
    ("Drift limit (T_B from sheet 1)", f'=IF({{T}}="","",IF({{T}}<0.7,0.025,0.02))', "0.000"),
    ("ELF drift case", "={case}&\"\"", None),
    ("Factor on ETABS drift – ELF", f'=IF({DR07}="Y",1,0.7*{R_})', "0.000"),
    ("Max DCR – ELF drift", '=IF(COUNT({dcr1})=0,"",MAX({dcr1}))', "0.000"),
    ("Check — ELF drift", '=IF({x}9="","MISSING DATA",IF({x}9<=1,"OK","FAIL"))', None),
    ("RS drift combination", "={rcase}&\"\"", None),
    ("Factor on ETABS drift – RS", f'=IF({RDR07}="Y",1,0.7*{R_})', "0.000"),
    ("Max DCR – RS drift", '=IF(COUNT({dcr2})=0,"",MAX({dcr2}))', "0.000"),
    ("Check — RS drift", '=IF({x}13="","MISSING DATA",IF({x}13<=1,"OK","FAIL"))', None),
]
for k, (lab, f, fmt) in enumerate(rows_4):
    rr = 6 + k
    key = lab.startswith("Check")
    put(ws, f"A{rr}", lab, F_BOLD if key else F_TXT, FL_KEY if key else None)
    for x, T, case, rcase, d1, d2 in (("B", TBX, DX, RDX, "D", "J"), ("C", TBY, DY, RDY, "G", "M")):
        put(ws, f"{x}{rr}", f.format(T=T, case=case, rcase=rcase, dcr1=rng4(d1), dcr2=rng4(d2), x=x), F_BOLD if key else F_TXT, fmt=fmt, align=MID)
status_cf(ws, "B10:C10")
status_cf(ws, "B14:C14")
banner(ws, D0 - 3, "STORY TABLE", "A", "N")
header(ws, D0 - 1, ["Story", "Include", "ELF X\ndrift", "DCR", "Status", "ELF Y\ndrift", "DCR", "Status",
                    "RS X\ndrift", "DCR", "Status", "RS Y\ndrift", "DCR", "Status"])
story_cols(ws, D0, drift=True)
for k in range(NS):
    rr = D0 + k
    ok = f'OR($A{rr}="",$B{rr}<>"Y")'
    groups = (("C", DX, "X", "$B$6", "$B$8", False), ("F", DY, "Y", "$C$6", "$C$8", False),
              ("I", RDX, "X", "$B$6", "$B$12", True), ("L", RDY, "Y", "$C$6", "$C$12", True))
    for c0, case, d, lim, fac, rs in groups:
        i0 = openpyxl.utils.column_index_from_string(c0)
        c1, c2 = L(i0 + 1), L(i0 + 2)
        pairs = [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", f'"{d}"')]
        val = maxabs(SDR, "Drift", pairs) if rs else maxifs(SDR, "Drift", pairs)
        put(ws, f"{c0}{rr}", f'=IF({ok},"",{blank0(val)})', fmt="0.000000", align=MID)
        put(ws, f"{c1}{rr}", f'=IF(OR({c0}{rr}="",{lim}=""),"",{c0}{rr}*{fac}/{lim})', fmt="0.000", align=MID)
        put(ws, f"{c2}{rr}", f'=IF($B{rr}="N","excl.",IF({c1}{rr}="","",IF({c1}{rr}<=1,"OK","FAIL")))', align=MID)
for c in "EHKN":
    status_cf(ws, f"{c}{D0}:{c}{D0 + NS - 1}")

# ================================================================== 5 Vertical irregularity
ws = S5
title(ws, "Vertical structural irregularities (Table 208-9)",
      "Paste Story Stiffness (design cases EQX / EQY). Masses come from sheet 1 and drifts from sheet 4 (design cases EQX / EQY). "
      "Each type has its own table below with its result; all results are collected at the top.", "K")
widths(ws, {"A": 18, "B": 9, **{L(i): 12 for i in range(3, 12)}})
STF = Area(ws, next_area(0), "Story Stiffness", [("Story", []), ("Output Case", ["OutputCase"]), ("Stiff X", ["StiffX"]), ("Stiff Y", ["StiffY"])],
           ["Stiff X", "StiffX"], "EQX, EQY")
BLK = {"T1": 20, "T2": 76, "T3": 132, "EX": 188}
END = lambda b: BLK[b] + NS - 1
rngb = lambda c, b: f"{c}{BLK[b]}:{c}{END(b)}"
RES = {b: END(b) + 2 for b in BLK}
INFO = {
    "T1": ("3B6E8F", "TYPE 1 — SOFT STORY (stiffness)", "Soft story if k < 70% of the story above, or < 80% of the average of the 3 stories above.",
           ["Story", "Include", "kX", "kX / k\nabove", "kX / avg\n3 above", "Soft X?", "kY", "kY / k\nabove", "kY / avg\n3 above", "Soft Y?"]),
    "T2": ("548235", "TYPE 2 — WEIGHT (MASS)", "Mass of a story > 150% of an adjacent story. Mark lighter roof / penthouse levels Y (exempt; yellow).",
           ["Story", "Include", "Mass (t)", "Lighter roof\n(exempt, Y)", "Mass /\nadjacent max", "Weight\nirregular?"]),
    "T3": ("7030A0", "TYPE 3 — VERTICAL GEOMETRIC", "LFRS plan dimension > 130% of the story above. Enter LFRS dimensions (yellow) to check; blank = NOT CHECKED.",
           ["Story", "Include", "LFRS Lx\n(m)", "LFRS Ly\n(m)", "Ratio to\nstory above", "Geometric\nirregular?"]),
    "EX": ("C55A11", "EXCEPTION FOR TYPES 1 AND 2 — drift ratio to the story above",
           "Types 1 and 2 need not be considered when no story drift ratio is > 1.3 × that of the story above (design cases, each step).",
           ["Story", "Include", "X step 1", "X step 2", "X step 3", "Max X", "Y step 1", "Y step 2", "Y step 3", "Max Y", "> 1.3 ?"]),
}
for b, (color, ttl, desc, heads) in INFO.items():
    r0 = BLK[b]
    banner(ws, r0 - 3, ttl, "A", L(len(heads)), color)
    ws.merge_cells(f"A{r0 - 2}:{L(len(heads))}{r0 - 2}")
    put(ws, f"A{r0 - 2}", desc, F_NOTE, align=WRAP, border=None)
    header(ws, r0 - 1, heads, color=color)
    story_cols(ws, r0)
for k in range(NS):
    # Type 1
    rr = BLK["T1"] + k
    for c0, comp, case in (("C", "Stiff X", EQX), ("G", "Stiff Y", EQY)):
        i0 = openpyxl.utils.column_index_from_string(c0)
        c1, c2, c3 = L(i0 + 1), L(i0 + 2), L(i0 + 3)
        put(ws, f"{c0}{rr}", f'=IF(OR($A{rr}="",$B{rr}<>"Y"),"",IFERROR(AVERAGEIFS({STF.col(comp)},{STF.col("Story")},$A{rr},{STF.col("Output Case")},{case}),""))',
            fmt="#,##0", align=MID)
        put(ws, f"{c1}{rr}", f'=IF(OR({c0}{rr}="",N({c0}{rr - 1})=0),"",{c0}{rr}/{c0}{rr - 1})' if k >= 1 else None, fmt="0.00", align=MID)
        put(ws, f"{c2}{rr}", f'=IF(OR({c0}{rr}="",COUNT({c0}{rr - 3}:{c0}{rr - 1})<3),"",{c0}{rr}/AVERAGE({c0}{rr - 3}:{c0}{rr - 1}))' if k >= 3 else None,
            fmt="0.00", align=MID)
        put(ws, f"{c3}{rr}", f'=IF($B{rr}="N","excl.",IF({c0}{rr}="","",IF(OR(AND({c1}{rr}<>"",N({c1}{rr})<0.7),AND({c2}{rr}<>"",N({c2}{rr})<0.8)),"YES","NO")))',
            align=MID)
    # Type 2
    rr = BLK["T2"] + k
    put(ws, f"C{rr}", f'=IF(OR($A{rr}="",$B{rr}<>"Y"),"",{q(S1)}$D${SR0 + k})', fmt="#,##0", align=MID)
    put(ws, f"D{rr}", None, F_MAN, FL_MAN, align=MID)
    adj = []
    for o in (-1, 1):
        if 0 <= k + o < NS:
            ro = rr + o
            adj.append(f'IF(AND(C{ro}<>"",D{ro}<>"Y",N(C{ro})>0),C{rr}/C{ro},0)')
    put(ws, f"E{rr}", f'=IF(OR(C{rr}="",D{rr}="Y"),"",MAX({",".join(adj)}))', fmt="0.00", align=MID)
    put(ws, f"F{rr}", f'=IF($B{rr}="N","excl.",IF(E{rr}="","",IF(E{rr}>1.5,"YES","NO")))', align=MID)
    # Type 3
    rr = BLK["T3"] + k
    put(ws, f"C{rr}", None, F_MAN, FL_MAN, align=MID)
    put(ws, f"D{rr}", None, F_MAN, FL_MAN, align=MID)
    if k >= 1:
        ra = rr - 1
        put(ws, f"E{rr}", f'=IF(OR($B{rr}<>"Y",$B{ra}<>"Y",COUNT(C{rr},D{rr},C{ra},D{ra})<4),"",MAX(C{rr}/C{ra},C{ra}/C{rr},D{rr}/D{ra},D{ra}/D{rr}))',
            fmt="0.00", align=MID)
    put(ws, f"F{rr}", f'=IF($B{rr}="N","excl.",IF(E{rr}="","",IF(E{rr}>1.3,"YES","NO")))', align=MID)
    # Exception
    rr = BLK["EX"] + k
    for cols, case, d in (("CDE", EQX, "X"), ("GHI", EQY, "Y")):
        for s, c in enumerate(cols, start=1):
            if k == 0:
                continue
            ra = rr - 1
            num = maxifs(SDR, "Drift", [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", f'"{d}"'), ("Step Number", s)])
            den = maxifs(SDR, "Drift", [("Story", f"$A{ra}"), ("Output Case", case), ("Direction", f'"{d}"'), ("Step Number", s)])
            put(ws, f"{c}{rr}", f'=IF(OR($A{rr}="",$A{ra}="",$B{rr}<>"Y",$B{ra}<>"Y"),"",IFERROR({num}/{den},""))', fmt="0.00", align=MID)
        mc = "F" if d == "X" else "J"
        if k >= 1:
            ra = rr - 1
            num0 = maxifs(SDR, "Drift", [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", f'"{d}"')])
            den0 = maxifs(SDR, "Drift", [("Story", f"$A{ra}"), ("Output Case", case), ("Direction", f'"{d}"')])
            put(ws, f"{mc}{rr}", f'=IF(COUNT({cols[0]}{rr}:{cols[2]}{rr})>0,MAX({cols[0]}{rr}:{cols[2]}{rr}),'
                                 f'IF(OR($A{rr}="",$A{ra}="",$B{rr}<>"Y",$B{ra}<>"Y"),"",IFERROR({num0}/{den0},"")))', F_BOLD, fmt="0.00", align=MID)
    put(ws, f"K{rr}", f'=IF(AND(F{rr}="",J{rr}=""),"",IF(MAX(N(F{rr}),N(J{rr}))>1.3,"YES","NO"))', align=MID)
dv(ws, [f"D{BLK['T2'] + k}" for k in range(NS)])
for c in "FJ":
    status_cf(ws, rngb(c, "T1"))
status_cf(ws, rngb("F", "T2"))
status_cf(ws, rngb("F", "T3"))
status_cf(ws, rngb("K", "EX"))
EXC = f"E{RES['EX']}"
res_f = {
    "T1": ("Result — Type 1 soft story", f'=IF(COUNT({rngb("C","T1")})+COUNT({rngb("G","T1")})=0,"MISSING DATA",IF(COUNTIF({rngb("F","T1")},"YES")+COUNTIF({rngb("J","T1")},"YES")=0,"NO",IF({EXC}="YES","NO (exempt – drift ratio rule)","YES")))'),
    "T2": ("Result — Type 2 weight (mass)", f'=IF(COUNT({rngb("C","T2")})=0,"MISSING DATA",IF(COUNTIF({rngb("F","T2")},"YES")=0,"NO",IF({EXC}="YES","NO (exempt – drift ratio rule)","YES")))'),
    "T3": ("Result — Type 3 vertical geometric", f'=IF(COUNT({rngb("E","T3")})=0,"NOT CHECKED (no LFRS dims)",IF(COUNTIF({rngb("F","T3")},"YES")>0,"YES","NO"))'),
    "EX": ("Exception applies? (no ratio > 1.3)", f'=IF(COUNT({rngb("F","EX")},{rngb("J","EX")})=0,"MISSING DATA",IF(MAX({rngb("F","EX")},{rngb("J","EX")})<=1.3,"YES","NO"))'),
}
for b, (lab, f) in res_f.items():
    rr = RES[b]
    ws.merge_cells(f"A{rr}:D{rr}")
    put(ws, f"A{rr}", lab, F_BOLD, FL_KEY)
    ws.merge_cells(f"E{rr}:H{rr}")
    put(ws, f"E{rr}", f, F_BOLD, align=MID)
    status_cf(ws, f"E{rr}")
# manual 4 / 5 and the results table at the top
M0 = BLK["EX"] + NS + 5
banner(ws, M0, "TYPES 4 AND 5 — manual (judge from the drawings)", "A", "K", "595959")
header(ws, M0 + 1, ["Type", "Description", "", "", "", "Present?\n(Y/N)"], color="595959")
ws.merge_cells(f"B{M0 + 1}:E{M0 + 1}")
for j, (t, d) in enumerate((("4", "In-plane discontinuity of vertical LFRS (offset > element length)"),
                            ("5", "Weak story (story strength < 80% of the story above)"))):
    rr = M0 + 2 + j
    put(ws, f"A{rr}", t, align=MID)
    ws.merge_cells(f"B{rr}:E{rr}")
    put(ws, f"B{rr}", d)
    put(ws, f"F{rr}", "N", F_MAN, FL_MAN, align=MID)
dv(ws, [f"F{M0 + 2}", f"F{M0 + 3}"])
banner(ws, 4, "RESULTS — vertical irregularity", "A", "K")
header(ws, 5, ["Type", "Description", "", "", "", "Result", "", "", "", "From"])
ws.merge_cells("B5:E5")
ws.merge_cells("F5:I5")
VR = [("1", "Stiffness – soft story", f"=E{RES['T1']}", "Type 1 table"),
      ("2", "Weight (mass)", f"=E{RES['T2']}", "Type 2 table"),
      ("3", "Vertical geometric", f"=E{RES['T3']}", "Type 3 table"),
      ("4", "In-plane discontinuity", f'=IF(F{M0 + 2}="Y","YES","NO")', "Manual"),
      ("5", "Weak story", f'=IF(F{M0 + 3}="Y","YES","NO")', "Manual"),
      ("–", "Exception for Types 1 & 2 applies?", f"=E{RES['EX']}", "Exception table")]
for j, (t, d, f, src) in enumerate(VR):
    rr = 6 + j
    put(ws, f"A{rr}", t, align=MID)
    ws.merge_cells(f"B{rr}:E{rr}")
    put(ws, f"B{rr}", d)
    ws.merge_cells(f"F{rr}:I{rr}")
    put(ws, f"F{rr}", f, F_BOLD, align=MID)
    put(ws, f"J{rr}", src, F_NOTE)
status_cf(ws, "F6:F10")
ok_dxf = DifferentialStyle(fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"), font=Font(color="006100", bold=True))
for cell in ("F11", f"E{RES['EX']}"):
    ws.conditional_formatting.add(cell, Rule(type="expression", formula=[f'{cell}="YES"'], dxf=ok_dxf, stopIfTrue=True))
    status_cf(ws, cell)
VRES = f"{q(S5)}$F$6:$F$10"

# ================================================================== 6 Plan irregularity + procedure
ws = S6
title(ws, "Plan irregularities (Table 208-10), regularity and required analysis procedure",
      "Type 1 comes from sheet 3; Types 2–5 are judged from the drawings (yellow). Vertical irregularities come from sheet 5.", "E")
widths(ws, {"A": 52, "B": 30, "C": 22, "D": 60, "E": 10})
banner(ws, 4, "A. PLAN IRREGULARITIES", "A", "D")
header(ws, 5, ["Type / description", "Present?", "", "Design consequence"])
t3 = q(S3)
plan = [("1 – Torsional irregularity (max drift > 1.2 × average)",
         f'=IF(OR(LEFT({t3}$B$7,3)="YES",LEFT({t3}$C$7,3)="YES"),"YES",IF(AND(LEFT({t3}$B$7,7)="MISSING",LEFT({t3}$C$7,7)="MISSING"),"MISSING DATA","NO"))',
         "Amplify accidental torsion by Ax (sheet 3)"),
        ("2 – Re-entrant corners (both projections > 15%)", "N", "Diaphragm and collector design"),
        ("3 – Diaphragm discontinuity (openings > 50%)", "N", "Semi-rigid diaphragm / transfer check"),
        ("4 – Out-of-plane offsets of vertical LFRS", "N", "Ω0 load combinations for supporting elements"),
        ("5 – Nonparallel systems", "N", "Orthogonal effects (100% + 30%)")]
for j, (d, v, cons) in enumerate(plan):
    rr = 6 + j
    put(ws, f"A{rr}", d)
    put(ws, f"B{rr}", v, F_MAN if j else F_BOLD, FL_MAN if j else None, align=MID)
    put(ws, f"D{rr}", cons, F_NOTE)
dv(ws, ["B7", "B8", "B9", "B10"])
status_cf(ws, "B6:B10")
banner(ws, 12, "B. REGULARITY", "A", "D")
put(ws, "A13", "Vertical irregularity (Types 1–5, sheet 5)")
put(ws, "B13", f'=IF(COUNTIF({VRES},"YES*")>0,"YES",IF(OR(LEFT({q(S5)}$F$6,7)="MISSING",LEFT({q(S5)}$F$7,7)="MISSING"),"MISSING DATA","NO"))', F_BOLD, align=MID)
put(ws, "A14", "Plan irregularity (Types 1–5)")
put(ws, "B14", '=IF(COUNTIF(B6:B10,"YES*")+COUNTIF(B7:B10,"Y")>0,"YES",IF(LEFT(B6,7)="MISSING","MISSING DATA","NO"))', F_BOLD, align=MID)
put(ws, "A15", "STRUCTURE", F_BOLD, FL_KEY)
put(ws, "B15", '=IF(OR(B13="YES",B14="YES"),"IRREGULAR",IF(OR(B13="MISSING DATA",B14="MISSING DATA"),"MISSING DATA","REGULAR"))', F_BOLD, align=MID)
status_cf(ws, "B13:B15")
REGULARITY = f"{q(S6)}$B$15"
banner(ws, 17, "C. REQUIRED ANALYSIS PROCEDURE (Sec. 208.5.1)", "A", "D")
header(ws, 18, ["Item", "Value", "Result", "Note"])
SAME = inp("Same structural system throughout height? (Y/N)")
proc = [
    ("Height hn (m)", f"={q(S1)}$B$16", f'=IF(B19>={inp("Static procedure height limit")},"YES – dynamic required (height ≥ limit)","NO")', "0.00"),
    ("No. of stories in the seismic range", f'=COUNTIF({q(S1)}$F${SR0}:$F${SR0 + NS - 1},"Y")', None, "0"),
    ("Structure regular?", "=B15", '=IF(B21="REGULAR","NO","INFO – irregular")', None),
    ("Vertical irregularity Type 1, 2 or 3?", f'=IF(COUNTIF({q(S5)}$F$6:$F$8,"YES*")>0,"YES","NO")', '=IF(B22="YES","YES – dynamic required","NO")', None),
    ("Zone 3/4, > 5 stories or > 20 m, different systems over height?",
     f'=IF(AND(OR({ZONE4}="Y",{Z}>=0.3),OR(B20>5,B19>20),{SAME}="N"),"YES","NO")', '=IF(B23="YES","YES – dynamic required","NO")', None),
    ("Soil profile SF and T > 0.7 s?", f'=IF(AND({inp("Soil profile type")}="SF",MAX(N({TBX}),N({TBY}))>0.7),"YES","NO")',
     '=IF(B24="YES","YES – dynamic required","NO")', None),
    ("Irregular and ≤ 5 stories or ≤ 20 m (static permitted)?", '=IF(AND(B21="IRREGULAR",OR(B20<=5,B19<=20)),"YES","NO")', None, None),
]
for j, (lab, v, res, fmt) in enumerate(proc):
    rr = 19 + j
    put(ws, f"A{rr}", lab)
    put(ws, f"B{rr}", v, fmt=fmt, align=MID)
    put(ws, f"C{rr}", res, align=MID)
status_cf(ws, "C19:C25")
put(ws, "A27", "REQUIRED PROCEDURE", F_BOLD, FL_KEY)
ws.merge_cells("B27:D27")
put(ws, "B27", f'=IF(AND(B21="MISSING DATA",LEFT(C22,3)<>"YES",LEFT(C19,3)<>"YES"),"MISSING DATA – paste the ETABS tables",'
               f'IF(OR(LEFT(C19,3)="YES",LEFT(C22,3)="YES",LEFT(C23,3)="YES",LEFT(C24,3)="YES"),"DYNAMIC (response spectrum) REQUIRED",'
               f'IF(OR(B21="REGULAR",B25="YES",{Z}<=0.075),"STATIC permitted (dynamic also allowed)","DYNAMIC (response spectrum) REQUIRED")))',
    F_BOLD, align=MID)
status_cf(ws, "B27")

# ================================================================== 7 P-Delta
ws = S7
title(ws, "P-Delta — stability coefficient θ = Px·Δ / (Vx·hsx)",
      "Paste Story Forces (gravity cases on Inputs section 7, and EQX / EQY). Px = Σ factor × P at the bottom of the story; "
      "Vx = story shear of EQX / EQY; Δ/h = drift ratio of EQX / EQY (Δs) from sheet 4. P-Δ need not be considered when θ ≤ 0.10, "
      "or in Zones 3 / 4 when Δ/h ≤ 0.02/R (UBC 1630.1.3).", "J")
widths(ws, {"A": 46, "B": 9, **{L(i): 13 for i in range(3, 11)}})
SFO = Area(ws, next_area(0), "Story Forces", [("Story", []), ("Output Case", ["OutputCase"]), ("Location", []), ("P", []), ("VX", []), ("VY", [])],
           ["VX"], "gravity cases (DEAD, SDL, LIVE …), EQX, EQY")
P0R = 15
banner(ws, 4, "RESULTS", "A", "E")
header(ws, 5, ["Item", "X", "Y", "", "Note"])
put(ws, "A6", "Max stability coefficient θ")
put(ws, "B6", f'=IF(COUNT(F{P0R}:F{P0R + NS - 1})=0,"",MAX(F{P0R}:F{P0R + NS - 1}))', fmt="0.000", align=MID)
put(ws, "C6", f'=IF(COUNT(I{P0R}:I{P0R + NS - 1})=0,"",MAX(I{P0R}:I{P0R + NS - 1}))', fmt="0.000", align=MID)
put(ws, "A7", "Check — P-Delta", F_BOLD, FL_KEY)
ws.merge_cells("B7:C7")
put(ws, "B7", f'=IF(AND(B6="",C6=""),"MISSING DATA",IF(COUNTIF(J{P0R}:J{P0R + NS - 1},"P-Δ*")>0,"P-Δ REQUIRED at "&COUNTIF(J{P0R}:J{P0R + NS - 1},"P-Δ*")&" stories (θ > 0.10)","OK – P-Δ need not be considered"))',
    F_BOLD, align=MID)
status_cf(ws, "B7")
banner(ws, P0R - 3, "STORY TABLE", "A", "J")
header(ws, P0R - 1, ["Story", "Include", "Px (kN)", "Vx – X\n(kN)", "Δ/h – X", "θ – X", "Vx – Y\n(kN)", "Δ/h – Y", "θ – Y", "Status"])
story_cols(ws, P0R)
grav = [(inp(f"Gravity case {i} for P-Delta  /  factor"), inp(f"Gravity case {i} for P-Delta  /  factor", "C")) for i in range(1, 7)]
for k in range(NS):
    rr = P0R + k
    ok = f'OR($A{rr}="",$B{rr}<>"Y")'
    psum = "+".join(f'IF({n}="",0,N({f})*ABS(SUMIFS({SFO.col("P")},{SFO.col("Story")},$A{rr},{SFO.col("Output Case")},{n},{SFO.col("Location")},"Bottom")))'
                    for n, f in grav)
    put(ws, f"C{rr}", f'=IF({ok},"",{psum})', fmt="#,##0", align=MID)
    for cv, cd, ct, comp, case, d in (("D", "E", "F", "VX", EQX, "X"), ("G", "H", "I", "VY", EQY, "Y")):
        put(ws, f"{cv}{rr}", f'=IF({ok},"",{blank0(maxabs(SFO, comp, [("Story", f"$A{rr}"), ("Output Case", case), ("Location", chr(34) + "Bottom" + chr(34))]))})',
            fmt="#,##0", align=MID)
        put(ws, f"{cd}{rr}", f'=IF({ok},"",{blank0(maxifs(SDR, "Drift", [("Story", f"$A{rr}"), ("Output Case", case), ("Direction", chr(34) + d + chr(34))]))})',
            fmt="0.00000", align=MID)
        put(ws, f"{ct}{rr}", f'=IF(OR(C{rr}="",{cv}{rr}="",{cd}{rr}=""),"",C{rr}*{cd}{rr}/{cv}{rr})', fmt="0.000", align=MID)
    put(ws, f"J{rr}", f'=IF($B{rr}="N","excl.",IF(AND(F{rr}="",I{rr}=""),"",IF(MAX(N(F{rr}),N(I{rr}))<=0.1,"OK",'
                      f'IF(AND({ZONE4}="Y",MAX(N(E{rr}),N(H{rr}))<=0.02/{R_}),"OK (Δ/h ≤ 0.02/R)","P-Δ REQUIRED"))))', align=MID)
status_cf(ws, f"J{P0R}:J{P0R + NS - 1}")

# ================================================================== 8 RS scaling
ws = S8
title(ws, "Response spectrum scaling — factors in the load combinations (Sec. 208.6.5.4)",
      "The RS load cases stay unscaled (I·g/R); scaling is done in load combinations. Paste Load Combination Definitions (optional) so the "
      "factors now in your combinations are read; otherwise type them on Inputs section 6. Base reactions come from sheet 1. Minimum "
      "fraction: 90% regular, 100% irregular, 80% regular site-specific, or a 100% / 90% / 80% override.", "D")
widths(ws, {"A": 56, "B": 20, "C": 20, "D": 62})
CMB = Area(ws, next_area(0), "Load Combination Definitions", [("Name", []), ("Load Name", ["LoadName", "Case Name"]), ("SF", ["Scale Factor", "ScaleFactor"])],
           ["SF", "Scale Factor"], "the RS design combination and the RS drift combinations")


def combo_factor(combo, case):
    nm, ld, sf = (CMB.colref[f] for f in ("Name", "Load Name", "SF"))
    rows = f"INDEX({CMB.rng},MATCH({combo},{CMB.col('Name')},0),{{c}}):INDEX({CMB.rng},MATCH({combo},{CMB.col('Name')},0)+{{n}},{{c}})"
    n = f'(IFERROR(MATCH("?*",{rows.format(c=nm, n="60").replace(f"MATCH({combo},{CMB.col("Name")},0),{nm}):", f"MATCH({combo},{CMB.col("Name")},0)+1,{nm}):")},0),61)-1)'
    win = f"SUMIFS({rows.format(c=sf, n=n)},{rows.format(c=ld, n=n)},{case})"
    return (f'IF(OR({combo}="",COUNTIF({CMB.col("Name")},{combo})=0),"",'
            f'IF(COUNTIF({CMB.col("Name")},{combo})>1,SUMIFS({CMB.col("SF")},{CMB.col("Name")},{combo},{CMB.col("Load Name")},{case}),{win}))')


DOWN = inp("Allow scaling DOWN to the minimum? (Y/N)")
SITE = inp("Site-specific spectrum used? (Y/N)")
BASIS = inp("Static V used for RS scaling (ETABS / HAND)")
s2 = q(S2)


def frac(ov, reg_cell):
    o = inp(ov)
    return (f'=IF(ISNUMBER({o}),{o},IF({reg_cell}="MISSING DATA","",IF({reg_cell}="IRREGULAR",1,IF({SITE}="Y",0.8,0.9))))')


def scaling(top, design):
    color = NAVY if design else "C55A11"
    banner(ws, top, "A. DESIGN SCALING – RS design combination vs design static V (sheet 1)" if design
           else "B. DRIFT SCALING – RS drift combinations vs drift static V (sheet 2)", "A", "D", color)
    header(ws, top + 1, ["Item", "X", "Y", "Note"], color=color)
    r0 = top + 2
    R = lambda i: r0 + i
    ov = "Minimum fraction – design scaling (CODE / 1.00 / 0.90 / 0.80)" if design else "Minimum fraction – drift scaling (CODE / 1.00 / 0.90 / 0.80)"
    rows = [
        ("RS load case (unscaled)", lambda c, k: f"={(RSX, RSY)[k]}&\"\"", None, "Inputs section 3"),
        ("ETABS base shear of the RS load case", lambda c, k: "=" + blank0(maxabs(BR, ("FX", "FY")[k], [("Output Case", (RSX, RSY)[k])])), "#,##0",
         "kN – Base Reactions (sheet 1)"),
        (("Static base shear V" if design else "Static drift base shear V (without 0.7R)"),
         (lambda c, k: f'=IF({BASIS}="HAND",{q(S1)}{c}27,{q(S1)}{c}30)') if design else (lambda c, k: f'=IF({BASIS}="HAND",{s2}{c}14,{s2}{c}18)'),
         "#,##0", "kN – sheet 1: ETABS reaction (or hand calc)" if design else "kN – sheet 2: ETABS drift reaction ÷ 0.7R (or hand calc)"),
        ("Regularity", lambda c, k: f"={REGULARITY}", None, "Sheet 6"),
        ("Minimum fraction of V", lambda c, k: frac(ov, f"{c}{R(3)}"), "0%", None),
        ("Basis of the minimum fraction", lambda c, k: f'=IF(ISNUMBER({inp(ov)}),"Inputs override",IF({c}{R(3)}="MISSING DATA","","Code – "&LOWER({c}{R(3)})&IF({SITE}="Y"," (site-specific)","")))', None, None),
        ("Target RS base shear = V × fraction", lambda c, k: f'=IF(OR({c}{R(2)}="",{c}{R(4)}=""),"",{c}{R(2)}*{c}{R(4)})', "#,##0", "kN"),
    ]
    if design:
        ovr = ("Factor on RS X in the design combination (blank = from pasted table)", "Factor on RS Y in the design combination (blank = from pasted table)")
        combo = inp("RS design combination")
        rows += [
            ("FACTOR NEEDED on the RS load case = target ÷ RS base shear", lambda c, k: f'=IF(OR({c}{R(1)}="",{c}{R(6)}=""),"",{c}{R(6)}/{c}{R(1)})', "0.0000",
             "Factor to put on the RS load case in the design combination"),
            ("Design combination", lambda c, k: f"={combo}&\"\"", None, "Inputs section 3"),
            ("Factor now in the combination", lambda c, k: f'=IF({inp(ovr[k])}<>"",{inp(ovr[k])},{combo_factor(combo, (RSX, RSY)[k])})', "0.0000",
             "Inputs override, else the pasted Load Combination Definitions"),
        ]
        need, now = R(7), R(9)
    else:
        ovr = ("Factor on RS X in RS drift combination X (blank = from pasted table)", "Factor on RS Y in RS drift combination Y (blank = from pasted table)")
        rows += [
            ("Scaling needed = target ÷ RS base shear", lambda c, k: f'=IF(OR({c}{R(1)}="",{c}{R(6)}=""),"",{c}{R(6)}/{c}{R(1)})', "0.0000", None),
            ("0.7R carried in the drift combination", lambda c, k: f'=IF({RDR07}="Y",0.7*{R_},1)', "0.000", "1 if the RS drift combinations do not include 0.7R"),
            ("FACTOR NEEDED on the RS load case = scaling × 0.7R", lambda c, k: f'=IF({c}{R(7)}="","",{c}{R(7)}*{c}{R(8)})', "0.0000",
             "Factor to put on the RS load case in the drift combination"),
            ("Drift combination", lambda c, k: f"={(RDX, RDY)[k]}&\"\"", None, "Inputs section 4"),
            ("ETABS base reaction of the drift combination", lambda c, k: "=" + blank0(maxabs(BR, ("FX", "FY")[k], [("Output Case", (RDX, RDY)[k])])), "#,##0",
             "kN – Base Reactions (sheet 1)"),
            ("Factor now in the combination",
             lambda c, k: f'=IF({inp(ovr[k])}<>"",{inp(ovr[k])},IF({combo_factor((RDX, RDY)[k], (RSX, RSY)[k])}<>"",{combo_factor((RDX, RDY)[k], (RSX, RSY)[k])},'
                          f'IF(OR({c}{R(11)}="",N({c}{R(1)})=0),"",{c}{R(11)}/{c}{R(1)})))', "0.0000",
             "Inputs override, else pasted definitions, else combination reaction ÷ RS base shear"),
        ]
        need, now = R(9), R(12)
    rows.append(("Check", lambda c, k: (
        f'=IF(OR({c}{need}="",{c}{now}=""),IF({c}{need}="","MISSING DATA","NOT READ – paste Load Combination Definitions or type the factor on Inputs"),'
        f'IF({c}{now}<{c}{need}*0.995,"CHECK – set factor to "&TEXT({c}{need},"0.0000"),'
        f'IF(AND({DOWN}="Y",{c}{now}>{c}{need}*1.005),"OK – may reduce to "&TEXT({c}{need},"0.0000"),"OK")))'), None,
        "OK when the factor in the combination ≥ the factor needed (0.5% tolerance)"))
    for k, (lab, fn, fmt, note) in enumerate(rows):
        rr = r0 + k
        key = lab.startswith(("FACTOR NEEDED", "Factor now", "Check"))
        put(ws, f"A{rr}", lab, F_BOLD if key else F_TXT, FL_KEY if key else None)
        for j, c in enumerate("BC"):
            put(ws, f"{c}{rr}", fn(c, j), F_BOLD if key else F_TXT, FL_KEY if lab.startswith(("FACTOR", "Factor now")) else None, fmt=fmt, align=MID)
        put(ws, f"D{rr}", note, F_NOTE)
    status_cf(ws, f"B{R(3)}:C{R(3)}")
    status_cf(ws, f"B{r0 + len(rows) - 1}:C{r0 + len(rows) - 1}")
    return {"rs": R(0), "combo": R(8) if design else R(10), "V": R(2), "frac": R(4), "target": R(6), "vrs": R(1),
            "need": need, "now": now, "check": r0 + len(rows) - 1}, r0 + len(rows)


RA, end = scaling(4, True)
RB, end = scaling(end + 2, False)

# ================================================================== Summary
ws = SUM
widths(ws, {"A": 52, "B": 20, "C": 20, "D": 20, "E": 20, "F": 26})
put(ws, "A1", "Lateral analysis checks — SUMMARY (copy-paste version)", Font(name=FONT, bold=True, size=16, color=NAVY), border=None)
put(ws, "A2", "NSCP 2015 Sec. 208 (UBC 97 Ch. 16). Paste the ETABS tables on sheets 1, 3, 4, 5, 7 and 8; results update here and on each sheet.",
    F_NOTE, border=None)
ws.sheet_view.showGridLines = False
row = [4]


def sec(text, heads, color=NAVY):
    banner(ws, row[0], text, "A", "F", color)
    row[0] += 1
    for j, h in enumerate(heads):
        put(ws, f"{L(1 + j)}{row[0]}", h, Font(name=FONT, bold=True, size=9, color=NAVY), FL_SUB, align=CENTER)
    row[0] += 1


def line(label, vals, sheet, fmt=None, status=False, bold=False):
    r = row[0]
    put(ws, f"A{r}", label, F_BOLD if bold else F_TXT)
    cols = {1: ["B"], 2: ["B", "D"]}.get(len(vals), list("BCDE"))
    for col in "BCDE":
        put(ws, f"{col}{r}", None, fmt=fmt, align=CENTER)
    for col, v in zip(cols, vals):
        put(ws, f"{col}{r}", v, F_BOLD if (bold or status) else F_TXT, fmt=fmt, align=CENTER)
    if len(vals) == 1:
        ws.merge_cells(f"B{r}:E{r}")
    elif len(vals) == 2:
        ws.merge_cells(f"B{r}:C{r}")
        ws.merge_cells(f"D{r}:E{r}")
    put(ws, f"F{r}", sheet, F_NOTE)
    if status:
        status_cf(ws, f"B{r}:E{r}")
        ws.row_dimensions[r].height = 26
    row[0] += 1


ref = lambda sh, c: f"={q(sh)}{c}"
sec("1. STATUS OF THE PASTED TABLES", ["Table", "Status", "", "", "", "Sheet"])
for area, sh in ((SD, "1"), (MS, "1"), (MO, "1"), (BR, "1"), (MAD, "3"), (MDP, "3"), (SDR, "4"), (STF, "5"), (SFO, "7"), (CMB, "8 (optional)")):
    line(area.ws[f"{L(area.c0)}3"].value.replace("PASTE ETABS TABLE:  ", ""), ["=" + area.status], sh, status=True)
row[0] += 1
sec("2. PERIODS AND BASE SHEAR", ["", "Design X", "Design Y", "Drift X", "Drift Y", "Sheet"])
line("Period used (s)", [ref(S1, "B20"), ref(S1, "C20"), ref(S2, "B8"), ref(S2, "C8")], "1 / 2", "0.000")
line("Static base shear V – hand calculation (kN)", [ref(S1, "B27"), ref(S1, "C27"), ref(S2, "B14"), ref(S2, "C14")], "1 / 2", "#,##0", bold=True)
line("Governing equation", [ref(S1, "B28"), ref(S1, "C28"), ref(S2, "B15"), ref(S2, "C15")], "1 / 2")
line("ETABS base shear (drift: ÷ 0.7R) (kN)", [ref(S1, "B30"), ref(S1, "C30"), ref(S2, "B18"), ref(S2, "C18")], "1 / 2", "#,##0")
line("Check", [ref(S1, "B32"), ref(S1, "C32"), ref(S2, "B20"), ref(S2, "C20")], "1 / 2", status=True)
row[0] += 1
sec("3. CHECKS", ["Check", "X", "", "Y", "", "Sheet"], "3B6E8F")
line("Modal mass participation ≥ 90%", [ref(S1, "B9"), ref(S1, "C9")], "1", status=True)
line("First modes translational (X = mode 1, Y = mode 2)", [ref(S1, "B11"), ref(S1, "C11")], "1", status=True)
line("Torsional irregularity (Plan Type 1)", [ref(S3, "B7"), ref(S3, "C7")], "3", status=True)
line("Accidental eccentricity ≥ 0.05·Ax", [ref(S3, "B12"), ref(S3, "C12")], "3", status=True)
line("ELF story drift", [ref(S4, "B10"), ref(S4, "C10")], "4", status=True)
line("RS story drift", [ref(S4, "B14"), ref(S4, "C14")], "4", status=True)
for j, lab in enumerate(["Vertical Type 1 – soft story", "Vertical Type 2 – weight", "Vertical Type 3 – geometric",
                         "Vertical Type 4 – in-plane discontinuity", "Vertical Type 5 – weak story"]):
    line(lab, [ref(S5, f"F{6 + j}")], "5", status=True)
line("Plan irregularity (Types 1–5)", [ref(S6, "B14")], "6", status=True)
line("Regularity", [ref(S6, "B15")], "6", status=True)
line("REQUIRED ANALYSIS PROCEDURE", [ref(S6, "B27")], "6", status=True)
line("P-Delta", [ref(S7, "B7")], "7", status=True)
row[0] += 1
sec("4. RESPONSE SPECTRUM SCALING", ["", "Design X", "Design Y", "Drift X", "Drift Y", "Sheet"], "C55A11")
rs = lambda key: [ref(S8, f"B{RA[key]}"), ref(S8, f"C{RA[key]}"), ref(S8, f"B{RB[key]}"), ref(S8, f"C{RB[key]}")]
line("Combination", rs("combo"), "8")
line("Target RS base shear (kN)", rs("target"), "8", "#,##0")
line("RS base shear of the load case (kN)", rs("vrs"), "8", "#,##0")
line("Factor needed in the combination", rs("need"), "8", "0.0000", bold=True)
line("Factor now in the combination", rs("now"), "8", "0.0000", bold=True)
line("Check", rs("check"), "8", status=True)

# ================================================================== How to use
ws = HOW
widths(ws, {"A": 30, "B": 44, "C": 50, "D": 50})
ws.sheet_view.showGridLines = False
put(ws, "A1", "Lateral analysis checks — copy-paste version (no API, no script)", F_TITLE, border=None)
steps = [
    "1. In ETABS set the units to kN, m, C and run the analysis.",
    "2. Fill the yellow cells on Inputs (code parameters, top / base story, case and combination names).",
    "3. For each table below: Display > Show Tables, tick the table, choose the load cases / combinations listed, open it, "
    "select the whole table with its header row and copy (Ctrl+A, Ctrl+C; or File > Export to Excel and copy the block).",
    "4. On the sheet named below click the yellow paste cell (row 9 of the yellow area, column T or further right) and paste (Ctrl+V). "
    "Row 4 shows the Status (OK when every needed column was found); row 6 shows the column where each needed field was found. "
    "If a new table is shorter than the old one, delete the old rows first.",
    "5. Read the results at the top of each sheet; everything is collected on Summary. Sheet 8 (RS scaling) comes last.",
]
for k, t in enumerate(steps):
    ws.merge_cells(f"A{3 + k}:D{3 + k}")
    put(ws, f"A{3 + k}", t, F_TXT, align=WRAP, border=None)
    ws.row_dimensions[3 + k].height = 30
header(ws, 9, ["Sheet", "ETABS table to paste", "Load cases / combinations to include", "Used for"])
tbl = [
    ("1_Design_Base_Shear", "Story Definitions", "—", "Story list, heights, hn"),
    ("1_Design_Base_Shear", "Mass Summary by Story", "—", "Story masses, seismic weight W"),
    ("1_Design_Base_Shear", "Modal Participating Mass Ratios", "Modal case", "T_B, mass participation, mode shapes"),
    ("1_Design_Base_Shear", "Base Reactions", "EQX, EQY, EQX_DRIFT, EQY_DRIFT, SPECX, SPECY, RS design and RS drift combinations",
     "ETABS base shears (sheets 1, 2, 8)"),
    ("3_Torsion", "Story Max Over Avg Drifts", "EQX, EQY", "Torsional irregularity"),
    ("3_Torsion", "Story Max Over Avg Displacements", "EQX, EQY", "Ax and required eccentricity"),
    ("4_Story_Drift", "Story Drifts", "EQX, EQY, EQX_DRIFT, EQY_DRIFT, RS drift combinations", "Drift checks; also sheets 5 and 7"),
    ("5_Vertical_Irreg", "Story Stiffness", "EQX, EQY", "Soft story"),
    ("7_P-Delta", "Story Forces", "Gravity cases (Inputs section 7), EQX, EQY", "Stability coefficient θ"),
    ("8_RS_Scaling", "Load Combination Definitions (optional)", "—", "Factors now in your combinations"),
]
for k, rowv in enumerate(tbl):
    for j, v in enumerate(rowv):
        put(ws, f"{L(1 + j)}{10 + k}", v, F_TXT, align=WRAP)
notes = [
    "Notes",
    "• Drift base shear (Sec. 208.5.10.3): T_B not capped and Eq. 208-10 disregarded; Eq. 208-11 (Zone 4) not applied unless switched on on Inputs (default N).",
    "• Torsional irregularity uses the static design cases with ±accidental eccentricity (all steps), not the response spectrum.",
    "• RS drift is checked in the direction of each combination (X combination → X drift, Y → Y). Orthogonal effects need a combination that includes them.",
    "• Stories with Include = N on sheet 1 are skipped in every check. Weak story (Type 5) and plan Types 2–5 are manual (yellow).",
    "• Needs Excel 2019 / Microsoft 365 (MAXIFS / MINIFS).",
]
for k, t in enumerate(notes):
    put(ws, f"A{22 + k}", t, F_BOLD if k == 0 else F_TXT, border=None)

wb.active = 1
for w in wb:
    w.sheet_view.tabSelected = w.title == "Summary"
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
