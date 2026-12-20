"""Build the Brookfield India REIT (BIRET) valuation model.
NAV (direct cap) + asset-level NOI build + DCF + FFO/AFFO + DDM + peer comps + sensitivities.
All outputs are live Excel formulas driven by the Inputs and Portfolio sheets."""
import datetime as dt
import json
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"
NAVY = "1F3864"
BLUE = Font(name=FONT, size=10, color="0000FF")
BLACK = Font(name=FONT, size=10, color="000000")
GREEN = Font(name=FONT, size=10, color="008000")
BOLD = Font(name=FONT, size=10, bold=True)
WHITE_B = Font(name=FONT, size=10, bold=True, color="FFFFFF")
TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
SUB = Font(name=FONT, size=10, italic=True, color="595959")
HDR_FILL = PatternFill("solid", fgColor=NAVY)
SEC_FILL = PatternFill("solid", fgColor="D9E1F2")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
OUT_FILL = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
TOP = Border(top=Side(style="thin", color="000000"))
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

M0 = '#,##0;(#,##0);"-"'
M1 = '#,##0.0;(#,##0.0);"-"'
M2 = '#,##0.00;(#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
X = '0.00"x"'
RS = '"₹"#,##0.00;("₹"#,##0.00);"-"'
DATE = 'dd-mmm-yyyy'

ROOT = Path(__file__).resolve().parents[1]
MD = json.loads((ROOT / "data" / "market_data.json").read_text())


def _d(s):
    return dt.date.fromisoformat(s[:10])


wb = Workbook()


def ws_new(name, title, subtitle, widths):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws["B2"] = title
    ws["B2"].font = TITLE
    ws["B3"] = subtitle
    ws["B3"].font = SUB
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    return ws


def put(ws, ref, val, font=BLACK, fmt=None, fill=None, bold=False, note=None, align=None):
    c = ws[ref]
    c.value = val
    f = Font(name=FONT, size=10, color=font.color, bold=bold or font.bold, italic=font.italic)
    c.font = f
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if note:
        c.comment = Comment(note, "Model")
    if align:
        c.alignment = Alignment(horizontal=align)
    return c


def header(ws, row, c1, labels, fill=HDR_FILL):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=c1 + i, value=lab)
        c.font = WHITE_B
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def section(ws, row, text, c1=2, c2=12):
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = SEC_FILL
    ws.cell(row=row, column=c1, value=text).font = Font(name=FONT, size=10, bold=True, color=NAVY)


# =====================================================================
# INPUTS
# =====================================================================
inp = ws_new("Inputs", "Inputs & Scenario Levers",
             "Blue = hard-coded input | Black = formula | Green = link to another sheet | Yellow = key lever. ₹ million unless stated.",
             {"A": 2, "B": 46, "C": 14, "D": 12, "E": 12, "F": 12, "G": 58})

section(inp, 5, "1. Market data (as at valuation date)", 2, 7)
rows = [
    (6, "Valuation date", dt.date(2026, 12, 20), DATE, "Model valuation date (user-selected)."),
    (7, "Current market price, CMP (₹/unit)", 318.17, RS, "BSE close 18-Dec-2026, Business Standard quote page."),
    (8, "Q2 FY27 total distribution (₹ M)", 4730.32, M2, "Brookfield India REIT Q2 FY27 results (quarter ended 30-Sep-2026)."),
    (9, "Q2 FY27 distribution per unit (₹)", 5.70, RS, "Brookfield India REIT Q2 FY27 results."),
    (11, "Reported NAV per unit, 30-Sep-2026 (₹)", 392.38, RS, "Declared fair-value NAV, Q2 FY27 results."),
    (12, "Reported GAV, 30-Sep-2026 (₹ M)", 604000, M0, "Q2 FY27 investor presentation: GAV ~₹604 B."),
    (13, "52-week high (₹)", 376.50, RS, "Shreni / exchange data as on 14-Dec-2026."),
    (14, "52-week low (₹)", 302.00, RS, "Shreni / exchange data as on 14-Dec-2026."),
    (15, "H1 FY27 actual DPU (₹)", 11.30, RS, "Q1 ₹5.60 + Q2 ₹5.70."),
    (16, "Reported LTV excl. shareholder instruments", 0.267, PCT, "Q2 FY27 presentation."),
    (17, "Committed occupancy, portfolio", 0.93, PCT, "Q2 FY27 presentation."),
    (18, "WALE, portfolio (years)", 6.9, M1, "Q2 FY27 presentation."),
]
for r, lab, v, fmt, note in rows:
    put(inp, f"B{r}", lab)
    put(inp, f"C{r}", v, BLUE, fmt)
    put(inp, f"G{r}", "Source: " + note, SUB)
LIVE = Font(name=FONT, size=10, color="008000")
for r, ref, fmt in [(6, "E6", DATE), (7, "D6", RS), (13, "D7", RS), (14, "D8", RS)]:
    put(inp, f"C{r}", f"=Market_Data!{ref}", LIVE, fmt)
    put(inp, f"G{r}", "LIVE: linked to Market_Data sheet (auto-refreshed by scripts/data_refresh.py)" + (" — valuation date = last BIRET close." if r == 6 else ""), SUB)
put(inp, "B10", "Units outstanding (M)", bold=True)
put(inp, "C10", "=C8/C9", fmt=M2, bold=True)
put(inp, "G10", "Derived: Q2 distribution ÷ DPU (cross-checks to ~₹26,404 cr market cap ÷ CMP).", SUB)
put(inp, "B19", "Market capitalisation (₹ M)")
put(inp, "C19", "=C7*C10", fmt=M0)

section(inp, 21, "2. Scenario levers", 2, 7)
put(inp, "B22", "Active scenario (1 = Bear, 2 = Base, 3 = Bull)", bold=True)
put(inp, "C22", 2, BLUE, "0", KEY_FILL)
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", showDropDown=False)
inp.add_data_validation(dv)
dv.add("C22")
put(inp, "D22", '=CHOOSE(C22,"Bear","Base","Bull")', bold=True)
header(inp, 23, 2, ["Lever", "Active", "Bear", "Base", "Bull", "Rationale"])
scen = [
    (24, "Stabilised committed occupancy", (0.93, 0.96, 0.975), PCT, "Mgmt guides ~96% by FY27-end, +100-150 bps the year after."),
    (25, "Years to reach stabilised occupancy", (4, 3, 2), "0", "Linear lease-up from current asset occupancy."),
    (26, "Contractual rent escalation p.a.", (0.040, 0.045, 0.048), PCT, "Indian office leases: ~15% every 3 yrs ≈ 4.8% p.a.; haircut for slippage."),
    (27, "Mark-to-market capture (% of gap)", (0.50, 1.00, 1.00), PCT, "Share of in-place vs market rent gap captured as leases roll."),
    (28, "Cap rate shift vs base (decimal)", (0.0050, 0.0, -0.0025), PCT2, "Applied to every asset's going-in cap rate."),
    (29, "DCF discount rate", (0.1225, 0.1175, 0.1125), PCT2, "Registered valuers typically use ~11.75% for completed Grade A office."),
    (30, "Exit cap spread over going-in cap", (0.0075, 0.0050, 0.0025), PCT2, "Terminal-year cap rate cushion."),
    (31, "Terminal DPU growth (DDM)", (0.035, 0.040, 0.045), PCT, "Below long-run nominal GDP; ≈ contractual escalation."),
]
for r, lab, (b, m, u), fmt, why in scen:
    put(inp, f"B{r}", lab)
    put(inp, f"C{r}", f"=CHOOSE($C$22,D{r},E{r},F{r})", fmt=fmt, fill=KEY_FILL, bold=True)
    for col, v in zip("DEF", (b, m, u)):
        put(inp, f"{col}{r}", v, BLUE, fmt)
    put(inp, f"G{r}", why, SUB)

section(inp, 33, "3. Operating costs & capital structure", 2, 7)
ops = [
    (34, "Maintenance capex (% of NOI)", 0.03, PCT, "Assumption: recurring capex / fit-out reserve."),
    (35, "REIT & HoldCo G&A, manager fees (% of NOI)", 0.035, PCT, "Assumption: manager + trustee + REIT-level overheads."),
    (36, "Current tax / MAT leakage (% of NOI)", 0.02, PCT, "Assumption: SPV-level MAT; mgmt guides ₹100-110 cr p.a. MAT savings over 2-3 yrs."),
    (37, "At-share interest-bearing net debt (₹ M)", 90000, M0, "Calibrated so FY27E model DPU ≈ H1 FY27 run-rate. Consolidated borrowings ₹155.8 B less cash ₹15.1 B (100% basis, incl. partner instruments)."),
    (38, "Average cost of debt", 0.073, PCT, "Q2 FY27 average interest rate 7.3%; 87% floating."),
    (39, "NDCF payout ratio", 1.00, PCT, "BIRET has distributed ~100% of NDCF; SEBI minimum is 90%."),
    (40, "Property-manager platform cap rate", 0.10, PCT, "Fee-type income valued at a higher cap rate than real estate."),
]
for r, lab, v, fmt, note in ops:
    put(inp, f"B{r}", lab)
    put(inp, f"C{r}", v, BLUE, fmt, fill=KEY_FILL if r == 37 else None)
    put(inp, f"G{r}", note, SUB)

section(inp, 42, "4. Cost of equity (DDM)", 2, 7)
ke = [
    (43, "Risk-free rate (India 10Y G-sec)", 0.073, PCT2, "10Y G-sec ~7.2-7.3% mid-Dec 2026."),
    (44, "Beta (REIT units)", 0.65, M2, "Assumption: listed Indian office REITs are low-beta income vehicles."),
    (45, "Equity risk premium", 0.065, PCT2, "Assumption: India ERP."),
]
for r, lab, v, fmt, note in ke:
    put(inp, f"B{r}", lab)
    put(inp, f"C{r}", v, BLUE, fmt)
    put(inp, f"G{r}", note, SUB)
put(inp, "C43", "=Market_Data!D13", GREEN, PCT2)
put(inp, "G43", "LIVE: linked to Market_Data (FRED/OECD monthly 10Y series, else last good value).", SUB)
put(inp, "B46", "Cost of equity, Ke", bold=True)
put(inp, "C46", "=C43+C44*C45", fmt=PCT2, bold=True, fill=KEY_FILL)

section(inp, 48, "5. Target-price weights", 2, 7)
for r, lab, v in [(49, "NAV (direct cap)", 0.30), (50, "DCF (asset-level, at share)", 0.40), (51, "DDM (distributions)", 0.30)]:
    put(inp, f"B{r}", lab)
    put(inp, f"C{r}", v, BLUE, PCT)
put(inp, "B52", "Check: weights sum to 100%")
put(inp, "C52", '=IF(ABS(SUM(C49:C51)-1)<0.0001,"OK","CHECK")', bold=True)

# =====================================================================
# PORTFOLIO
# =====================================================================
pf = ws_new("Portfolio", "Portfolio Snapshot — 30 September 2026",
            "Asset data at 100% unless stated. Rents ₹/sf/month (warm shell). NOI ₹ M. Source notes in column S.",
            {"A": 2, "B": 34, "C": 12, "D": 16, "E": 9, "F": 9, "G": 9, "H": 8, "I": 9, "J": 9, "K": 9,
             "L": 11, "M": 11, "N": 12, "O": 9, "P": 12, "Q": 9, "R": 10, "S": 60})
cols = ["Asset", "City", "Segment", "Econ. interest", "Op. area (MSF)", "Committed occ.", "WALE (yrs)",
        "In-place rent", "Market rent", "MTM gap", "Q2 FY27 NOI", "Run-rate NOI (x4)", "Valuer GAV (100%)",
        "Implied yield", "GAV at share", "Going-in cap", "NCP?", "Source / basis"]
header(pf, 5, 2, cols)
pf.row_dimensions[5].height = 30

P_SRC = "Q2 FY27 investor presentation (econ. interest, area, occ., WALE, in-place rent, asset value); market rent from FY26 Annual Report 'Properties at a glance' (31-Mar-2026)."
assets = [
    # name, city, seg, int, area, occ, wale, inrent, mktrent, noi_q2 (None = formula), gav, cap, ncp
    ("Ecoworld", "Bengaluru", "Office", 0.87, 7.1, 0.95, 6.4, 108, 117.5, 2179, 153000, 0.0700, "N"),
    ("Downtown Powai – IT/Commercial", "Mumbai", "Office", 0.50, 2.9, 0.95, 3.6, 189, 170.1, "DTP", 91000, 0.0700, "N"),
    ("Downtown Powai – SEZ (Kensington)", "Mumbai", "Office (SEZ)", 1.00, 1.6, 0.97, 8.4, 140, 160.0, "DTP", 34000, 0.0725, "N"),
    ("Candor TechSpace G1", "Gurugram", "Office (SEZ)", 0.50, 3.8, 0.93, 6.1, 86, 88.6, 914, 61000, 0.0725, "N"),
    ("Candor TechSpace G2", "Gurugram", "Office (SEZ)", 0.72, 4.1, 0.84, 8.3, 92, 91.5, 642, 48000, 0.0725, "N"),
    ("Candor TechSpace N1", "Noida", "Office", 1.00, 2.0, 0.95, 7.8, 66, 72.0, 421, 31000, 0.0750, "N"),
    ("Candor TechSpace N2", "Noida", "Office (SEZ)", 1.00, 4.0, 0.92, 8.8, 66, 70.4, 729, 51000, 0.0750, "N"),
    ("Candor TechSpace K1", "Kolkata", "Office (SEZ)", 1.00, 3.2, 0.98, 9.4, 51, 55.4, 505, 39000, 0.0800, "N"),
    ("Worldmark, Aerocity", "New Delhi", "Office (NCP)", 0.50, 1.5, 0.95, 5.4, 236, 235.0, "NCP", 49000, 0.0675, "Y"),
    ("Worldmark, Gurugram", "Gurugram", "Office (NCP)", 0.50, 0.8, 0.96, 5.5, 94, 85.0, "NCP", 12000, 0.0750, "Y"),
    ("Airtel Center", "Gurugram", "Office (NCP)", 0.50, 0.7, 1.00, 0.6, 134, 135.0, "NCP", 15000, 0.0725, "Y"),
    ("Pavilion Mall", "Ludhiana", "Retail (NCP)", 0.50, 0.4, 0.70, 5.0, 66, 61.0, "NCP", 3000, 0.0900, "Y"),
    ("GBKC Floors", "Mumbai (BKC)", "Office", 0.50, 0.3, 0.96, 6.6, 371, 371.0, "GBKC", 18000, 0.0650, "N"),
]
R0 = 6
NA = len(assets)
RP = R0 + NA          # platform row (19)
RT = RP + 1           # total row (20)
# reconciliation block
RC = RT + 3
put(pf, f"B{RC}", "NOI reconciliation & allocation inputs (₹ M, Q2 FY27)", bold=True)
recon = [
    (RC + 1, "Reported consolidated NOI, Q2 FY27", 7672.19, "Q2 FY27 results: NOI ₹7,672.19 M (excludes equity-accounted NCP)."),
    (RC + 2, "Downtown Powai combined NOI, Q2 FY27", 1922, "Q2 FY27 presentation, SPV-level NOI."),
    (RC + 3, "North Commercial Portfolio NOI, Q2 FY27 (100%)", 1401, "Q2 FY27 presentation; NCP is 50% equity-accounted."),
    (RC + 4, "GBKC Floors NOI booked in Q2 FY27 (part period)", 2, "Q2 FY27 presentation; consolidated only from SPA date."),
]
for r, lab, v, note in recon:
    put(pf, f"B{r}", lab)
    put(pf, f"L{r}", v, BLUE, M1)
    put(pf, f"S{r}", note, SUB)
DTP_SUM = f"(F{R0+1}*I{R0+1}*G{R0+1}+F{R0+2}*I{R0+2}*G{R0+2})"
NCP_GAV = f"SUMIFS($N${R0}:$N${RP-1},$R${R0}:$R${RP-1},\"Y\")"
for i, a in enumerate(assets):
    r = R0 + i
    name, city, seg, it, area, occ, wale, ir, mr, noi, gav, cap, ncp = a
    put(pf, f"B{r}", name)
    put(pf, f"C{r}", city)
    put(pf, f"D{r}", seg)
    put(pf, f"E{r}", it, BLUE, "0%")
    put(pf, f"F{r}", area, BLUE, M1)
    put(pf, f"G{r}", occ, BLUE, "0%")
    put(pf, f"H{r}", wale, BLUE, M1)
    put(pf, f"I{r}", ir, BLUE, M1)
    put(pf, f"J{r}", mr, BLUE, M1)
    put(pf, f"K{r}", f"=IF(I{r}>0,J{r}/I{r}-1,0)", fmt=PCT)
    if noi == "DTP":
        put(pf, f"L{r}", f"=$L${RC+2}*F{r}*I{r}*G{r}/{DTP_SUM}", fmt=M1)
        src = "NOI: Downtown Powai combined ₹1,922 M split by area × rent × occupancy (derived)."
    elif noi == "NCP":
        put(pf, f"L{r}", f"=$L${RC+3}*N{r}/{NCP_GAV}", fmt=M1)
        src = "NOI: NCP total ₹1,401 M allocated by asset value (derived)."
    elif noi == "GBKC":
        put(pf, f"L{r}", f"=F{r}*I{r}*G{r}*3", fmt=M1, note="Run-rate estimate: area (MSF) × rent × occupancy × 3 months. Q2 booked only ₹2 M (part period).")
        src = "NOI: run-rate estimate (area × rent × occ. × 3); market rent assumed = in-place (not disclosed)."
    else:
        put(pf, f"L{r}", noi, BLUE, M1)
        src = "NOI: Q2 FY27 presentation, SPV-level."
    put(pf, f"M{r}", f"=L{r}*4", fmt=M0)
    put(pf, f"N{r}", gav, BLUE, M0)
    put(pf, f"O{r}", f"=IF(N{r}>0,M{r}/N{r},0)", fmt=PCT2)
    put(pf, f"P{r}", f"=N{r}*E{r}", fmt=M0)
    put(pf, f"Q{r}", cap, BLUE, PCT2, fill=KEY_FILL)
    put(pf, f"R{r}", ncp, BLUE, align="center")
    put(pf, f"S{r}", src + " " + ("Cap rate: analyst assumption by micro-market." if i == 0 else ""), SUB)
# platform row
put(pf, f"B{RP}", "Property-manager platform & unallocated NOI")
put(pf, f"C{RP}", "—")
put(pf, f"D{RP}", "Platform")
put(pf, f"E{RP}", 1.0, BLUE, "0%")
put(pf, f"G{RP}", f"=G{R0}", fmt="0%", note="Not used: platform NOI grows with escalation only.")
put(pf, f"H{RP}", 1, BLUE, M1)
put(pf, f"K{RP}", 0, BLUE, PCT)
consol = "+".join(f"L{R0+i}" for i, a in enumerate(assets) if a[12] == "N" and a[9] != "GBKC")
put(pf, f"L{RP}", f"=L{RC+1}-({consol})-L{RC+4}", fmt=M1)
put(pf, f"M{RP}", f"=L{RP}*4", fmt=M0)
put(pf, f"N{RP}", 0, BLUE, M0, note="Embedded in asset valuations by the valuer; valued separately in this model.")
put(pf, f"O{RP}", 0, fmt=PCT2)
put(pf, f"P{RP}", f"=N{RP}*E{RP}", fmt=M0)
put(pf, f"Q{RP}", "=Inputs!C40", GREEN, PCT2)
put(pf, f"R{RP}", "N", BLUE, align="center")
put(pf, f"S{RP}", "Residual: reported NOI less listed consolidated assets (CIOP fees, other).", SUB)
# totals
put(pf, f"B{RT}", "Total portfolio", bold=True)
for col, fmt in [("F", M1), ("L", M1), ("M", M0), ("N", M0), ("P", M0)]:
    put(pf, f"{col}{RT}", f"=SUM({col}{R0}:{col}{RP})", fmt=fmt, bold=True)
put(pf, f"G{RT}", f"=SUMPRODUCT(F{R0}:F{RP-1},G{R0}:G{RP-1})/SUM(F{R0}:F{RP-1})", fmt="0.0%", bold=True)
put(pf, f"I{RT}", f"=SUMPRODUCT(F{R0}:F{RP-1},I{R0}:I{RP-1})/SUM(F{R0}:F{RP-1})", fmt=M1, bold=True)
put(pf, f"O{RT}", f"=M{RT}/N{RT}", fmt=PCT2, bold=True)
for c in range(2, 20):
    pf.cell(row=RT, column=c).border = TOP
put(pf, f"B{RT+1}", "Check: valuer GAV vs reported ₹604 B (rounding)")
put(pf, f"N{RT+1}", f"=N{RT}-Inputs!C12", GREEN, M0)
pf.freeze_panes = "C6"

# =====================================================================
# NOI BUILD
# =====================================================================
YEARS = [f"FY{y}E" for y in range(27, 39)]   # FY27E..FY38E (12 cols)
NY = len(YEARS)
C0 = 4  # first year column D
nb = ws_new("NOI_Build", "Asset-level NOI Build (FY27E – FY38E)",
            "FY27E = Q2 FY27 run-rate. NOI_t = run-rate × (occupancy_t ÷ current occupancy) × rent index_t. ₹ M.",
            {"A": 2, "B": 34, "C": 10})
for j in range(NY):
    nb.column_dimensions[CL(C0 + j)].width = 10
nb_hdr_row = 5
put(nb, "B5", "Fiscal year (ending 31-Mar)", bold=True)
put(nb, "B6", "Year index (n)", bold=True)
for j, y in enumerate(YEARS):
    c = nb.cell(row=5, column=C0 + j, value=y)
    c.font = WHITE_B
    c.fill = HDR_FILL
    c.alignment = Alignment(horizontal="center")
    put(nb, f"{CL(C0+j)}6", j, BLUE if j == 0 else BLACK, "0")
    if j > 0:
        nb[f"{CL(C0+j)}6"] = f"={CL(C0+j-1)}6+1"
put(nb, "C5", "Driver", bold=True)

blocks = {}
cur = 8


def block(title):
    global cur
    section(nb, cur, title, 2, C0 + NY - 1)
    start = cur + 1
    cur = start + NA + 1 + 2
    return start


NROWS = NA + 1  # assets + platform
# Block A: occupancy
bA = block("A. Committed occupancy by asset")
for i in range(NROWS):
    r = bA + i
    pr = R0 + i
    put(nb, f"B{r}", f"=Portfolio!B{pr}", GREEN)
    put(nb, f"C{r}", f"=Portfolio!G{pr}", GREEN, "0%")
    for j in range(NY):
        col = CL(C0 + j)
        f = (f"=IF($C{r}>=Inputs!$C$24,$C{r},$C{r}+(Inputs!$C$24-$C{r})*MIN({col}$6/Inputs!$C$25,1))")
        put(nb, f"{col}{r}", f, fmt="0.0%")
# Block B: rent index
bB = block("B. Rent index (contractual escalation + mark-to-market capture over WALE)")
for i in range(NROWS):
    r = bB + i
    pr = R0 + i
    put(nb, f"B{r}", f"=Portfolio!B{pr}", GREEN)
    put(nb, f"C{r}", f"=Portfolio!K{pr}", GREEN, PCT)
    for j in range(NY):
        col = CL(C0 + j)
        if j == 0:
            put(nb, f"{col}{r}", 1, BLUE, "0.000")
        else:
            prev = CL(C0 + j - 1)
            span = f"MAX(1,ROUND(Portfolio!$H${pr},0))"
            f = (f"={prev}{r}*(1+Inputs!$C$26+IF({col}$6<={span},$C{r}*Inputs!$C$27/{span},0))")
            put(nb, f"{col}{r}", f, fmt="0.000")
# Block C: NOI 100%
bC = block("C. NOI at 100% (₹ M)")
for i in range(NROWS):
    r = bC + i
    pr = R0 + i
    put(nb, f"B{r}", f"=Portfolio!B{pr}", GREEN)
    put(nb, f"C{r}", f"=Portfolio!M{pr}", GREEN, M0)
    for j in range(NY):
        col = CL(C0 + j)
        if i == NROWS - 1:   # platform: escalation only
            f = f"=$C{r}*(1+Inputs!$C$26)^{col}$6"
        else:
            f = f"=$C{r}*({col}{bA+i}/$C{bA+i})*{col}{bB+i}"
        put(nb, f"{col}{r}", f, fmt=M0)
rC_tot = bC + NROWS
put(nb, f"B{rC_tot}", "Total NOI at 100%", bold=True)
for j in range(NY):
    col = CL(C0 + j)
    put(nb, f"{col}{rC_tot}", f"=SUM({col}{bC}:{col}{bC+NROWS-1})", fmt=M0, bold=True)
    nb[f"{col}{rC_tot}"].border = TOP
# Block D: NOI at share
bD = block("D. NOI at BIRET's economic share (₹ M)")
for i in range(NROWS):
    r = bD + i
    pr = R0 + i
    put(nb, f"B{r}", f"=Portfolio!B{pr}", GREEN)
    put(nb, f"C{r}", f"=Portfolio!E{pr}", GREEN, "0%")
    for j in range(NY):
        col = CL(C0 + j)
        put(nb, f"{col}{r}", f"={col}{bC+i}*$C{r}", fmt=M0)
rD_tot = bD + NROWS
put(nb, f"B{rD_tot}", "Total NOI at share", bold=True)
put(nb, f"B{rD_tot+1}", "  YoY growth")
for j in range(NY):
    col = CL(C0 + j)
    put(nb, f"{col}{rD_tot}", f"=SUM({col}{bD}:{col}{bD+NROWS-1})", fmt=M0, bold=True, fill=OUT_FILL)
    nb[f"{col}{rD_tot}"].border = TOP
    if j > 0:
        put(nb, f"{col}{rD_tot+1}", f"={col}{rD_tot}/{CL(C0+j-1)}{rD_tot}-1", fmt=PCT)
put(nb, f"B{rD_tot+2}", "Check: FY27E at-share total ties to Portfolio run-rate × interest")
put(nb, f"D{rD_tot+2}", f"=ROUND(D{rD_tot}-SUMPRODUCT(Portfolio!M{R0}:M{RP},Portfolio!E{R0}:E{RP}),2)", fmt=M2)
nb.freeze_panes = "D7"

YCOL = {y: CL(C0 + j) for j, y in enumerate(YEARS)}   # FY27E->D ...
F28 = YCOL["FY28E"]

# =====================================================================
# NAV
# =====================================================================
nv = ws_new("NAV", "NAV — Direct Capitalisation of Forward (FY28E) NOI",
            "Asset value at share = FY28E NOI at share ÷ (going-in cap + scenario shift). Liabilities calibrated to reported NAV. ₹ M.",
            {"A": 2, "B": 38, "C": 14, "D": 11, "E": 14, "F": 14, "G": 12, "H": 11})
header(nv, 5, 2, ["Asset", "FY28E NOI at share", "Cap rate", "Model value at share", "Valuer GAV at share", "Model vs valuer", "Share of value"])
nv.row_dimensions[5].height = 30
N0 = 6
for i in range(NROWS):
    r = N0 + i
    pr = R0 + i
    put(nv, f"B{r}", f"=Portfolio!B{pr}", GREEN)
    put(nv, f"C{r}", f"=NOI_Build!{F28}{bD+i}", GREEN, M0)
    put(nv, f"D{r}", f"=Portfolio!Q{pr}+Inputs!$C$28", GREEN, PCT2)
    put(nv, f"E{r}", f"=C{r}/D{r}", fmt=M0)
    put(nv, f"F{r}", f"=Portfolio!P{pr}", GREEN, M0)
    put(nv, f"G{r}", f"=IF(F{r}>0,E{r}/F{r}-1,0)", fmt=PCT)
NT = N0 + NROWS
put(nv, f"B{NT}", "Gross asset value at share", bold=True)
for col in "CEF":
    put(nv, f"{col}{NT}", f"=SUM({col}{N0}:{col}{NT-1})", fmt=M0, bold=True)
    nv[f"{col}{NT}"].border = TOP
put(nv, f"D{NT}", f"=C{NT}/E{NT}", fmt=PCT2, bold=True, note="NOI-weighted portfolio cap rate.")
put(nv, f"G{NT}", f"=E{NT}/F{NT}-1", fmt=PCT, bold=True)
for i in range(NROWS):
    put(nv, f"H{N0+i}", f"=E{N0+i}/$E${NT}", fmt=PCT)

L = NT + 2
section(nv, L, "Bridge to equity", 2, 8)
put(nv, f"B{L+1}", "Valuer GAV at share")
put(nv, f"E{L+1}", f"=F{NT}", fmt=M0)
put(nv, f"B{L+2}", "Reported NAV (₹/unit × units)")
put(nv, f"E{L+2}", "=Inputs!C11*Inputs!C10", GREEN, M0)
put(nv, f"B{L+3}", "Implied net debt & other liabilities at share (calibrated)", bold=True)
put(nv, f"E{L+3}", f"=E{L+1}-E{L+2}", fmt=M0, bold=True, fill=OUT_FILL,
    note="Backs out everything between at-share GAV and reported NAV: net debt, partner instruments, DTL, working capital.")
LIAB = f"NAV!$E${L+3}"
put(nv, f"B{L+5}", "Model gross asset value at share")
put(nv, f"E{L+5}", f"=E{NT}", fmt=M0)
put(nv, f"B{L+6}", "Less: net debt & other liabilities at share")
put(nv, f"E{L+6}", f"=-E{L+3}", fmt=M0)
put(nv, f"B{L+7}", "Model NAV (equity)", bold=True)
put(nv, f"E{L+7}", f"=E{L+5}+E{L+6}", fmt=M0, bold=True)
nv[f"E{L+7}"].border = TOP
put(nv, f"B{L+8}", "Units outstanding (M)")
put(nv, f"E{L+8}", "=Inputs!C10", GREEN, M2)
put(nv, f"B{L+9}", "Model NAV per unit (₹)", bold=True)
put(nv, f"E{L+9}", f"=E{L+7}/E{L+8}", fmt=RS, bold=True, fill=OUT_FILL)
NAV_PU = f"NAV!$E${L+9}"
put(nv, f"B{L+10}", "Upside / (downside) vs CMP")
put(nv, f"E{L+10}", f"=E{L+9}/Inputs!C7-1", fmt=PCT)
put(nv, f"B{L+11}", "CMP ÷ reported NAV (P/NAV)")
put(nv, f"E{L+11}", "=Inputs!C7/Inputs!C11", fmt=X)
put(nv, f"B{L+13}", "Implied cap rate at CMP", bold=True)
put(nv, f"B{L+14}", "  Market cap + liabilities = implied GAV at share")
put(nv, f"E{L+14}", f"=Inputs!C19+E{L+3}", fmt=M0)
put(nv, f"B{L+15}", "  Implied cap rate on FY28E NOI", bold=True)
put(nv, f"E{L+15}", f"=C{NT}/E{L+14}", fmt=PCT2, bold=True, fill=OUT_FILL)
put(nv, f"B{L+16}", "  Implied cap on valuer GAV (FY28E NOI ÷ valuer GAV)")
put(nv, f"E{L+16}", f"=C{NT}/F{NT}", fmt=PCT2)
NAV_ROWS = (N0, NT - 1)

# =====================================================================
# DCF
# =====================================================================
dcf = ws_new("DCF", "DCF — Unlevered Cash Flows at Share, 10-Year Hold",
             "Stub (valuation date → 31-Mar-2027) + FY28E–FY37E; terminal value on FY38E cash flow at exit cap. Mid-period discounting. ₹ M.",
             {"A": 2, "B": 40, "C": 12})
DY = ["FY27E"] + [f"FY{y}E" for y in range(28, 38)]   # 11 periods
D0 = 4
for j in range(len(DY) + 1):
    dcf.column_dimensions[CL(D0 + j)].width = 11
header(dcf, 5, D0, [("FY27E stub" if y == "FY27E" else y) for y in DY] + ["Terminal"])
put(dcf, "B5", "Period", bold=True)
labels = {6: "Period end date", 7: "Mid-period date", 8: "Year fraction in period", 9: "Discount time (yrs)",
          11: "NOI at share", 12: "Less: maintenance capex", 13: "Less: REIT G&A & fees", 14: "Less: tax leakage",
          15: "Unlevered free cash flow", 17: "Discount factor", 18: "PV of cash flow"}
for r, t in labels.items():
    put(dcf, f"B{r}", t, bold=r in (15, 18))
for j, y in enumerate(DY):
    col = CL(D0 + j)
    fyr = 2000 + int(y[2:4])
    put(dcf, f"{col}6", f"=DATE({fyr},3,31)", fmt=DATE)
    if j == 0:
        put(dcf, f"{col}7", f"=Inputs!$C$6+({col}6-Inputs!$C$6)/2", fmt=DATE)
        put(dcf, f"{col}8", f"=({col}6-Inputs!$C$6)/365", fmt="0.000")
    else:
        put(dcf, f"{col}7", f"=DATE({fyr-1},9,30)", fmt=DATE)
        put(dcf, f"{col}8", 1, BLUE, "0.000")
    put(dcf, f"{col}9", f"=({col}7-Inputs!$C$6)/365", fmt="0.00")
    src = YCOL[y]
    put(dcf, f"{col}11", f"=NOI_Build!{src}{rD_tot}*{col}8", GREEN, M0)
    put(dcf, f"{col}12", f"=-{col}11*Inputs!$C$34", fmt=M0)
    put(dcf, f"{col}13", f"=-{col}11*Inputs!$C$35", fmt=M0)
    put(dcf, f"{col}14", f"=-{col}11*Inputs!$C$36", fmt=M0)
    put(dcf, f"{col}15", f"=SUM({col}11:{col}14)", fmt=M0, bold=True)
    dcf[f"{col}15"].border = TOP
    put(dcf, f"{col}17", f"=1/(1+Inputs!$C$29)^{col}9", fmt="0.0000")
    put(dcf, f"{col}18", f"={col}15*{col}17", fmt=M0)
TC = CL(D0 + len(DY))   # terminal column
LC = CL(D0 + len(DY) - 1)  # last period col (FY37E)
FC = CL(D0)
put(dcf, f"{TC}6", f"={LC}6", fmt=DATE)
put(dcf, f"{TC}9", f"=({TC}6-Inputs!$C$6)/365", fmt="0.00")
put(dcf, f"{TC}11", f"=NOI_Build!{YCOL['FY38E']}{rD_tot}", GREEN, M0)
put(dcf, f"{TC}12", f"=-{TC}11*Inputs!$C$34", fmt=M0)
put(dcf, f"{TC}13", f"=-{TC}11*Inputs!$C$35", fmt=M0)
put(dcf, f"{TC}14", f"=-{TC}11*Inputs!$C$36", fmt=M0)
put(dcf, f"{TC}15", f"=SUM({TC}11:{TC}14)", fmt=M0, bold=True)
put(dcf, f"{TC}17", f"=1/(1+Inputs!$C$29)^{TC}9", fmt="0.0000")

put(dcf, "B21", "Terminal value", bold=True)
put(dcf, "B22", "NOI-weighted going-in cap (from NAV)")
put(dcf, "E22", f"=NAV!D{NT}", GREEN, PCT2)
put(dcf, "B23", "Exit cap rate")
put(dcf, "E23", "=E22+Inputs!C30", fmt=PCT2)
put(dcf, "B24", "Terminal value (FY38E cash flow ÷ exit cap)")
put(dcf, "E24", f"={TC}15/E23", fmt=M0)
put(dcf, "B25", "PV of terminal value")
put(dcf, "E25", f"=E24*{TC}17", fmt=M0)

put(dcf, "B27", "Valuation", bold=True)
put(dcf, "B28", "Sum of PV of cash flows")
put(dcf, "E28", f"=SUM({FC}18:{LC}18)", fmt=M0)
put(dcf, "B29", "PV of terminal value")
put(dcf, "E29", "=E25", fmt=M0)
put(dcf, "B30", "Enterprise value at share", bold=True)
put(dcf, "E30", "=E28+E29", fmt=M0, bold=True)
dcf["E30"].border = TOP
put(dcf, "B31", "Less: net debt & other liabilities at share")
put(dcf, "E31", f"=-{LIAB}", GREEN, M0)
put(dcf, "B32", "Equity value", bold=True)
put(dcf, "E32", "=E30+E31", fmt=M0, bold=True)
put(dcf, "B33", "Units outstanding (M)")
put(dcf, "E33", "=Inputs!C10", GREEN, M2)
put(dcf, "B34", "DCF value per unit (₹)", bold=True)
put(dcf, "E34", "=E32/E33", fmt=RS, bold=True, fill=OUT_FILL)
DCF_PU = "DCF!$E$34"
put(dcf, "B35", "Upside / (downside) vs CMP")
put(dcf, "E35", "=E34/Inputs!C7-1", fmt=PCT)
put(dcf, "B37", "Diagnostics", bold=True)
put(dcf, "B38", "Terminal value as % of EV")
put(dcf, "E38", "=E29/E30", fmt=PCT)
put(dcf, "B39", "Implied going-in yield on EV (FY28E NOI ÷ EV)")
put(dcf, "E39", f"=NOI_Build!{F28}{rD_tot}/E30", fmt=PCT2)
put(dcf, "B40", "EV vs valuer GAV at share")
put(dcf, "E40", f"=E30/NAV!F{NT}-1", fmt=PCT)
put(dcf, "B41", "Discount rate (active scenario)")
put(dcf, "E41", "=Inputs!C29", GREEN, PCT2)
dcf.freeze_panes = "D6"
DCF_CF = f"DCF!${FC}$15:${LC}$15"
DCF_T = f"DCF!${FC}$9:${LC}$9"

# =====================================================================
# FFO / AFFO / DDM
# =====================================================================
ff = ws_new("FFO_DDM", "FFO, AFFO, Distributions & Dividend Discount Model",
            "REIT-level, at economic share. Net debt held flat (refinanced at maturity). ₹ M unless stated.",
            {"A": 2, "B": 40, "C": 12})
FY = [f"FY{y}E" for y in range(27, 38)]
for j in range(len(FY) + 1):
    ff.column_dimensions[CL(D0 + j)].width = 11
header(ff, 5, D0, FY)
put(ff, "B5", "Fiscal year", bold=True)
fl = {6: "NOI at share", 7: "Less: REIT G&A & fees", 8: "EBITDA", 9: "Less: net interest", 10: "Less: tax leakage",
      11: "FFO", 12: "Less: maintenance capex", 13: "AFFO (≈ NDCF)", 14: "Distribution (AFFO × payout)",
      15: "Units (M)", 16: "FFO per unit (₹)", 17: "DPU (₹)", 18: "DPU growth", 19: "Distribution yield on CMP",
      20: "Interest cover (EBITDA ÷ interest)", 21: "Net debt ÷ EBITDA"}
for r, t in fl.items():
    put(ff, f"B{r}", t, bold=r in (8, 11, 13, 17))
for j, y in enumerate(FY):
    col = CL(D0 + j)
    src = YCOL[y]
    put(ff, f"{col}6", f"=NOI_Build!{src}{rD_tot}", GREEN, M0)
    put(ff, f"{col}7", f"=-{col}6*Inputs!$C$35", fmt=M0)
    put(ff, f"{col}8", f"={col}6+{col}7", fmt=M0, bold=True)
    put(ff, f"{col}9", "=-Inputs!$C$37*Inputs!$C$38", fmt=M0)
    put(ff, f"{col}10", f"=-{col}6*Inputs!$C$36", fmt=M0)
    put(ff, f"{col}11", f"=SUM({col}8:{col}10)", fmt=M0, bold=True)
    put(ff, f"{col}12", f"=-{col}6*Inputs!$C$34", fmt=M0)
    put(ff, f"{col}13", f"={col}11+{col}12", fmt=M0, bold=True)
    put(ff, f"{col}14", f"={col}13*Inputs!$C$39", fmt=M0)
    put(ff, f"{col}15", "=Inputs!$C$10", GREEN, M2)
    put(ff, f"{col}16", f"={col}11/{col}15", fmt=M2)
    put(ff, f"{col}17", f"={col}14/{col}15", fmt=M2, bold=True, fill=OUT_FILL)
    if j > 0:
        put(ff, f"{col}18", f"={col}17/{CL(D0+j-1)}17-1", fmt=PCT)
    put(ff, f"{col}19", f"={col}17/Inputs!$C$7", fmt=PCT)
    put(ff, f"{col}20", f"=IF({col}9<0,-{col}8/{col}9,0)", fmt=X)
    put(ff, f"{col}21", f"=Inputs!$C$37/{col}8", fmt=X)
    for r in (11, 13):
        ff[f"{col}{r}"].border = TOP
put(ff, "B23", "Calibration check", bold=True)
put(ff, "B24", "FY27E model DPU")
put(ff, "E24", f"={FC}17", fmt=RS)
put(ff, "B25", "H1 FY27 actual DPU annualised (× 2)")
put(ff, "E25", "=Inputs!C15*2", GREEN, RS)
put(ff, "B26", "Variance")
put(ff, "E26", "=E24/E25-1", fmt=PCT)
put(ff, "G24", "Calibrate Inputs!C37 (at-share debt) so the variance stays within ±3%.", SUB)

# DDM
put(ff, "B28", "Dividend discount model", bold=True)
put(ff, "B29", "Discount time (yrs, from DCF)")
put(ff, "B30", "DPU in period (₹)")
put(ff, "B31", "Discount factor at Ke")
put(ff, "B32", "PV of DPU (₹)")
for j, y in enumerate(FY):
    col = CL(D0 + j)
    put(ff, f"{col}29", f"=DCF!{col}9", GREEN, "0.00")
    put(ff, f"{col}30", f"={col}17*DCF!{col}8", fmt=M2)
    put(ff, f"{col}31", f"=1/(1+Inputs!$C$46)^{col}29", fmt="0.0000")
    put(ff, f"{col}32", f"={col}30*{col}31", fmt=M2)
LF = CL(D0 + len(FY) - 1)
put(ff, "B34", "Sum of PV of DPU (₹)")
put(ff, "E34", f"=SUM({FC}32:{LF}32)", fmt=RS)
put(ff, "B35", "Terminal DPU growth")
put(ff, "E35", "=Inputs!C31", GREEN, PCT)
put(ff, "B36", "Cost of equity, Ke")
put(ff, "E36", "=Inputs!C46", GREEN, PCT2)
put(ff, "B37", "Terminal value (₹) = DPU FY37E × (1+g) ÷ (Ke − g)")
put(ff, "E37", f"={LF}17*(1+E35)/(E36-E35)", fmt=RS)
put(ff, "B38", "PV of terminal value (₹)")
put(ff, "E38", f"=E37/(1+E36)^DCF!{TC}9", fmt=RS)
put(ff, "B39", "DDM value per unit (₹)", bold=True)
put(ff, "E39", "=E34+E38", fmt=RS, bold=True, fill=OUT_FILL)
DDM_PU = "FFO_DDM!$E$39"
put(ff, "B40", "Upside / (downside) vs CMP")
put(ff, "E40", "=E39/Inputs!C7-1", fmt=PCT)
put(ff, "B41", "Terminal value as % of DDM value")
put(ff, "E41", "=E38/E39", fmt=PCT)
ff.freeze_panes = "D6"
DDM_DPU = f"FFO_DDM!${FC}$30:${LF}$30"
DDM_T = f"FFO_DDM!${FC}$29:${LF}$29"

# =====================================================================
# COMPS
# =====================================================================
cp = ws_new("Comps", "Listed Indian REIT Trading Comparables",
            "Prices LIVE from Market_Data; NAV at 30-Sep-2026; DPU = latest quarter (Q2 FY27) × 4. Nexus (retail) shown for reference, excluded from office medians.",
            {"A": 2, "B": 30, "C": 11, "D": 11, "E": 10, "F": 11, "G": 11, "H": 10, "I": 12, "J": 12, "K": 9, "L": 60})
header(cp, 5, 2, ["REIT", "Unit price (₹)", "NAV / unit (₹)", "P / NAV", "Q2 FY27 DPU (₹)", "Annualised DPU (₹)",
                  "Distribution yield", "Mkt cap (₹ cr)", "GAV (₹ cr)", "Office peer?", "Source"])
cp.row_dimensions[5].height = 30
PEER_LINK = {0: "D9", 1: "D10", 2: "D11", 3: "D12"}
PEER_UNITS = {0: 948.0, 1: 662.1, 2: 4433.6, 3: 1513.2}   # M units = mkt cap / price, SectorAlpha 13-Dec-2026
peers = [
    ("Embassy Office Parks REIT", 432, 524.74, 7.07, 40954, 73990, "Y",
     "Price & mkt cap: SectorAlpha 13-Dec-2026; NAV, DPU, GAV: Embassy Q2 FY27 release (29-Oct-2026)."),
    ("Mindspace Business Parks REIT", 500, 565.10, 6.67, 33107, 55190, "Y",
     "Price & mkt cap: SectorAlpha 13-Dec-2026; NAV, DPU, GAV: Mindspace Q2 FY27 results (3-Nov-2026)."),
    ("Knowledge Realty Trust", 112, 126.55, 1.723, 49656, 68863, "Y",
     "Price & mkt cap: SectorAlpha 13-Dec-2026; NAV, DPU, GAV: KRT Q2 FY27 results (Nov-2026)."),
    ("Nexus Select Trust (retail)", 162, 171.70, 2.367, 24514, None, "N",
     "Price & mkt cap: SectorAlpha 13-Dec-2026; NAV, DPU: Nexus Q2 FY27 results (3-Nov-2026)."),
]
for i, (n, px, nav, dpu, mc, gav, off, src) in enumerate(peers):
    r = 6 + i
    put(cp, f"B{r}", n)
    put(cp, f"C{r}", f"=Market_Data!{PEER_LINK[i]}", GREEN, M2)
    put(cp, f"D{r}", nav, BLUE, M2)
    put(cp, f"E{r}", f"=C{r}/D{r}", fmt=X)
    put(cp, f"F{r}", dpu, BLUE, M2)
    put(cp, f"G{r}", f"=F{r}*4", fmt=M2)
    put(cp, f"H{r}", f"=G{r}/C{r}", fmt=PCT2)
    put(cp, f"I{r}", f"=C{r}*{PEER_UNITS[i]}/10", fmt=M0, note=f"Units {PEER_UNITS[i]:,.1f} M (derived: mkt cap ÷ price, 13-Dec-2026) × live price.")
    put(cp, f"J{r}", gav if gav else "n/a", BLUE, M0, align=None if gav else "right")
    put(cp, f"K{r}", off, BLUE, align="center")
    put(cp, f"L{r}", src, SUB)
rb = 10
put(cp, f"B{rb}", "Brookfield India REIT (subject)", bold=True)
put(cp, f"C{rb}", "=Inputs!C7", GREEN, M2)
put(cp, f"D{rb}", "=Inputs!C11", GREEN, M2)
put(cp, f"E{rb}", f"=C{rb}/D{rb}", fmt=X, bold=True)
put(cp, f"F{rb}", "=Inputs!C9", GREEN, M2)
put(cp, f"G{rb}", f"=F{rb}*4", fmt=M2)
put(cp, f"H{rb}", f"=G{rb}/C{rb}", fmt=PCT2, bold=True)
put(cp, f"I{rb}", "=Inputs!C19/10", GREEN, M0)
put(cp, f"J{rb}", "=Inputs!C12/10", GREEN, M0)
put(cp, f"K{rb}", "—", align="center")
put(cp, f"L{rb}", "Links to Inputs sheet.", SUB)
for c in range(2, 13):
    cp.cell(row=rb, column=c).fill = OUT_FILL
stats = [(12, "Office peers — median", "MEDIAN"), (13, "Office peers — min", "MIN"), (14, "Office peers — max", "MAX")]
for r, lab, fn in stats:
    put(cp, f"B{r}", lab, bold=True)
    for col in "EH":
        # array-free: office peers are rows 6-8 (flag Y)
        put(cp, f"{col}{r}", f"={fn}({col}6:{col}8)", fmt=X if col == "E" else PCT2, bold=True)
put(cp, "L12", "Office peers = rows flagged 'Y' (Embassy, Mindspace, KRT).", SUB)
put(cp, "B16", "Implied BIRET value per unit (₹)", bold=True)
header(cp, 17, 2, ["Method", "Low", "Median", "High"])
put(cp, "B18", "Peer P/NAV × BIRET reported NAV")
put(cp, "C18", "=E13*Inputs!$C$11", fmt=RS)
put(cp, "D18", "=E12*Inputs!$C$11", fmt=RS)
put(cp, "E18", "=E14*Inputs!$C$11", fmt=RS)
put(cp, "B19", "FY28E model DPU ÷ peer yield")
put(cp, "C19", f"=FFO_DDM!$E$17/H14", fmt=RS)
put(cp, "D19", f"=FFO_DDM!$E$17/H12", fmt=RS)
put(cp, "E19", f"=FFO_DDM!$E$17/H13", fmt=RS)
put(cp, "B21", "Reading: BIRET trades at a deeper discount to NAV and a higher yield than office peers — the market prices in its NCR/Kolkata exposure, partner-held minorities and SEZ vacancy.", SUB)

# =====================================================================
# SENSITIVITY
# =====================================================================
sn = ws_new("Sensitivity", "Sensitivity Tables (live formulas — no Excel Data Tables needed)",
            "Axes are centred on the active scenario. Values in ₹ per unit.",
            {"A": 2, "B": 30, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 4, "I": 30})
NOI_R = f"NAV!$C${NAV_ROWS[0]}:$C${NAV_ROWS[1]}"
CAP_R = f"NAV!$D${NAV_ROWS[0]}:$D${NAV_ROWS[1]}"
UNITS = "Inputs!$C$10"


def grid(top, title, rlabel, clabel, rcentre, rstep, rfmt, ccentre, cstep, cfmt, formula):
    put(sn, f"B{top}", title, bold=True)
    put(sn, f"B{top+1}", f"Rows: {rlabel}  |  Columns: {clabel}", SUB)
    hr = top + 2
    for k in range(5):
        c = sn.cell(row=hr, column=3 + k)
        c.value = f"={ccentre}+({k-2})*{cstep}"
        c.number_format = cfmt
        c.font = WHITE_B
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center")
    for i in range(5):
        r = hr + 1 + i
        c = sn.cell(row=r, column=2)
        c.value = f"={rcentre}+({i-2})*{rstep}"
        c.number_format = rfmt
        c.font = WHITE_B
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center")
        for k in range(5):
            cc = sn.cell(row=r, column=3 + k)
            cc.value = formula(f"$B{r}", f"{CL(3+k)}${hr}")
            cc.number_format = RS
            cc.font = BLACK
            cc.border = BOX
            if i == 2 and k == 2:
                cc.font = BOLD
    rng = f"C{hr+1}:G{hr+5}"
    sn.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color="F8696B",
                                                      mid_type="percentile", mid_value=50, mid_color="FFEB84",
                                                      end_type="max", end_color="63BE7B"))
    return hr


g1 = grid(5, "1. NAV per unit — cap-rate shift vs FY28E NOI change",
          "cap-rate shift (bps, on top of scenario)", "FY28E NOI change", "0", "0.0025", '+0.00%;-0.00%;0.00%',
          "0", "0.05", '+0%;-0%;0%',
          lambda r, c: f"=(SUMPRODUCT({NOI_R}/({CAP_R}+{r}))*(1+{c})-{LIAB})/{UNITS}")
g2 = grid(15, "2. DCF value per unit — discount rate vs exit cap rate",
          "discount rate", "exit cap rate", "Inputs!$C$29", "0.005", PCT2, "DCF!$E$23", "0.0025", PCT2,
          lambda r, c: f"=(SUMPRODUCT({DCF_CF},1/(1+{r})^{DCF_T})+DCF!${TC}$15/{c}/(1+{r})^DCF!${TC}$9-{LIAB})/{UNITS}")
g3 = grid(25, "3. DDM value per unit — cost of equity vs terminal growth",
          "cost of equity", "terminal DPU growth", "Inputs!$C$46", "0.005", PCT2, "Inputs!$C$31", "0.005", PCT,
          lambda r, c: f"=SUMPRODUCT({DDM_DPU},1/(1+{r})^{DDM_T})+FFO_DDM!${LF}$17*(1+{c})/({r}-{c})/(1+{r})^DCF!${TC}$9")
put(sn, "I8", "Centre cell (bold) = active-scenario value.", SUB)
put(sn, "I9", "Check: NAV grid centre − NAV sheet", SUB)
put(sn, "I10", f"=ROUND(E{g1+3}-{NAV_PU},4)", fmt=M2)
put(sn, "I18", "Check: DCF grid centre − DCF sheet", SUB)
put(sn, "I19", f"=ROUND(E{g2+3}-{DCF_PU},4)", fmt=M2)
put(sn, "I28", "Check: DDM grid centre − DDM sheet", SUB)
put(sn, "I29", f"=ROUND(E{g3+3}-{DDM_PU},4)", fmt=M2)

# =====================================================================
# DASHBOARD
# =====================================================================
db = ws_new("Dashboard", "Brookfield India REIT (NSE: BIRET) — Valuation Summary",
            "Educational, independent valuation project. Not investment advice. ₹ per unit unless stated.",
            {"A": 2, "B": 36, "C": 13, "D": 13, "E": 13, "F": 13, "G": 4, "H": 34, "I": 14})
put(db, "B5", "Scenario", bold=True)
put(db, "C5", "=Inputs!D22", GREEN, bold=True)
put(db, "D5", "← change on Inputs!C22", SUB)
put(db, "H5", "Market data as of", bold=True)
put(db, "I5", "=Market_Data!E6", GREEN, DATE, align="right")
put(db, "H6", "Data status")
put(db, "I6", '=IF(COUNTIF(Market_Data!G6:G13,"ok")=8,"All live","Check Market_Data")', GREEN, align="right")

header(db, 7, 2, ["Valuation method", "Low", "Base", "High", "Weight"])
vm = [
    (8, "NAV — direct cap (±25 bps cap)", f"=Sensitivity!E{g1+4}", f"={NAV_PU}", f"=Sensitivity!E{g1+2}", "=Inputs!C49"),
    (9, "DCF — asset level (±50 bps discount)", f"=Sensitivity!E{g2+4}", f"={DCF_PU}", f"=Sensitivity!E{g2+2}", "=Inputs!C50"),
    (10, "DDM — distributions (±50 bps Ke)", f"=Sensitivity!E{g3+4}", f"={DDM_PU}", f"=Sensitivity!E{g3+2}", "=Inputs!C51"),
    (11, "Peer P/NAV (office peers, min–max)", "=Comps!C18", "=Comps!D18", "=Comps!E18", None),
    (12, "Peer distribution yield (min–max)", "=Comps!C19", "=Comps!D19", "=Comps!E19", None),
    (13, "52-week trading range", "=Inputs!C14", "=Inputs!C7", "=Inputs!C13", None),
]
for r, lab, lo, base, hi, w in vm:
    put(db, f"B{r}", lab)
    put(db, f"C{r}", lo, GREEN, RS)
    put(db, f"D{r}", base, GREEN, RS, bold=True)
    put(db, f"E{r}", hi, GREEN, RS)
    if w:
        put(db, f"F{r}", w, GREEN, PCT)
put(db, "B15", "Blended target value per unit", bold=True)
put(db, "D15", "=SUMPRODUCT(D8:D10,F8:F10)", fmt=RS, bold=True, fill=OUT_FILL)
put(db, "B16", "Current market price (CMP)")
put(db, "D16", "=Inputs!C7", GREEN, RS)
put(db, "B17", "Upside / (downside) to target", bold=True)
put(db, "D17", "=D15/D16-1", fmt=PCT, bold=True, fill=OUT_FILL)
put(db, "B18", "Forward total return (FY28E yield + upside)")
put(db, "D18", "=D17+FFO_DDM!E19", fmt=PCT)
put(db, "B19", "Indicative view (educational)", bold=True)
put(db, "D19", '=IF(D17>0.15,"Positive",IF(D17<-0.05,"Negative","Neutral"))', bold=True)

put(db, "H7", "Key metrics", bold=True)
km = [
    (8, "Units outstanding (M)", "=Inputs!C10", M1),
    (9, "Market cap (₹ M)", "=Inputs!C19", M0),
    (10, "Reported GAV (₹ M)", "=Inputs!C12", M0),
    (11, "Reported NAV / unit", "=Inputs!C11", RS),
    (12, "P / reported NAV", "=Inputs!C7/Inputs!C11", X),
    (13, "Implied cap rate at CMP", f"=NAV!E{L+15}", PCT2),
    (14, "LTV (excl. shareholder instruments)", "=Inputs!C16", PCT),
    (15, "Committed occupancy / WALE (yrs)", '=TEXT(Inputs!C17,"0%")&" / "&TEXT(Inputs!C18,"0.0")', None),
    (16, "FY27E DPU (model)", "=FFO_DDM!D17", RS),
    (17, "FY28E DPU (model)", "=FFO_DDM!E17", RS),
    (18, "FY28E distribution yield on CMP", "=FFO_DDM!E19", PCT2),
    (19, "DPU CAGR FY27E–FY32E", "=(FFO_DDM!I17/FFO_DDM!D17)^(1/5)-1", PCT),
]
for r, lab, f, fmt in km:
    put(db, f"H{r}", lab)
    put(db, f"I{r}", f, GREEN, fmt, align="right")

put(db, "H21", "Distribution history (₹ / unit)", bold=True)
hist = [(22, "FY25 (actual)", 19.25, "FY25 annual report."), (23, "FY26 (actual)", 21.40, "Q4 FY26 release: ₹21.40 for FY26."),
        (24, "H1 FY27 (actual)", "=Inputs!C15", None), (25, "FY27E (model)", "=FFO_DDM!D17", None)]
for r, lab, v, note in hist:
    put(db, f"H{r}", lab)
    put(db, f"I{r}", v, BLUE if note else GREEN, RS, note=("Source: " + note) if note else None)

# football field helper (rows 30+)
put(db, "B28", "Football field data (chart helper)", bold=True)
header(db, 29, 2, ["Method", "Low", "Range"])
for k, (r, lab, *_rest) in enumerate(vm):
    rr = 30 + k
    put(db, f"B{rr}", f"=B{r}")
    put(db, f"C{rr}", f"=MIN(C{r},E{r})", fmt=M0)
    put(db, f"D{rr}", f"=ABS(E{r}-C{r})", fmt=M0)
ch = BarChart()
ch.type = "bar"
ch.grouping = "stacked"
ch.overlap = 100
ch.title = "Valuation football field (₹ / unit)"
ch.y_axis.title = "₹ per unit"
data = Reference(db, min_col=3, max_col=4, min_row=29, max_row=35)
cats = Reference(db, min_col=2, min_row=30, max_row=35)
ch.add_data(data, titles_from_data=True)
ch.set_categories(cats)
ch.series[0].graphicalProperties.noFill = True
ch.series[0].graphicalProperties.line.noFill = True
ch.series[1].graphicalProperties.solidFill = NAVY
ch.legend = None
ch.roundedCorners = False
ch.title.overlay = False
ch.y_axis.title.overlay = False
ch.x_axis.delete = False
ch.y_axis.delete = False
ch.y_axis.scaling.min = 250
ch.y_axis.scaling.max = 475
ch.y_axis.majorGridlines = None
ch.x_axis.scaling.orientation = "maxMin"
ch.height = 8.5
ch.width = 18
db.add_chart(ch, "H27")
put(db, "B37", "CMP for reference on the chart: see D16. Low/high bounds come from the Sensitivity and Comps sheets.", SUB)

# =====================================================================
# COVER + SOURCES
# =====================================================================
cv = wb["Sheet"]
cv.title = "Cover"
cv.sheet_view.showGridLines = False
cv.column_dimensions["A"].width = 2
cv.column_dimensions["B"].width = 26
cv.column_dimensions["C"].width = 90
put(cv, "B2", "Brookfield India Real Estate Trust (NSE: BIRET)", TITLE)
cv["B2"].font = Font(name=FONT, size=18, bold=True, color=NAVY)
put(cv, "B3", "Independent valuation model — NAV, DCF, FFO/AFFO, DDM and trading comparables", SUB)
put(cv, "B4", f"Market data as of {MD['prices']['BIRET']['date']} (auto-refreshed) | Fundamentals as at 30-Sep-2026 (Q2 FY27) | ₹ million unless stated", SUB)
AUTHOR = "Malaveka"   # <-- edit your name here
put(cv, "B5", f"Prepared by {AUTHOR}", BOLD)
put(cv, "B6", "Sheet", bold=True)
put(cv, "C6", "What it does", bold=True)
idx = [
    ("Dashboard", "Valuation summary, blended target, key metrics, football field."),
    ("Inputs", "Market data, Bear/Base/Bull scenario selector, costs, capital structure, cost of equity."),
    ("Market_Data", "LIVE prices, 52-week range and 10Y G-sec, written by the daily GitHub Actions refresh."),
    ("Portfolio", "13 assets + platform: economic interest, area, occupancy, WALE, rents, NOI, valuer GAV, cap rates."),
    ("NOI_Build", "Asset-level NOI FY27E–FY38E: occupancy lease-up × escalation × mark-to-market capture."),
    ("NAV", "Direct capitalisation of FY28E NOI at share; liabilities calibrated to reported NAV; implied cap at CMP."),
    ("DCF", "Unlevered cash flows at share with stub period, mid-period discounting and exit-cap terminal value."),
    ("FFO_DDM", "FFO → AFFO → distributions → DPU; dividend discount model at cost of equity."),
    ("Comps", "Embassy, Mindspace, Knowledge Realty, Nexus: P/NAV and distribution yield."),
    ("Sensitivity", "Three live 5×5 grids: cap rate × NOI, discount × exit cap, Ke × growth."),
    ("Sources", "Every hard-coded figure and where it came from."),
]
for i, (s, d) in enumerate(idx):
    c = cv.cell(row=7 + i, column=2, value=s)
    c.hyperlink = f"#'{s}'!A1"
    c.font = Font(name=FONT, size=10, color="0563C1", underline="single")
    put(cv, f"C{7+i}", d)
put(cv, "B18", "Colour code", bold=True)
legend = [("Blue text", "Hard-coded input — edit these", BLUE, None), ("Black text", "Formula", BLACK, None),
          ("Green text", "Link to another sheet", GREEN, None), ("Yellow fill", "Key assumption / scenario lever", BLACK, KEY_FILL),
          ("Green fill", "Key output", BLACK, OUT_FILL)]
for i, (a, b, f, fill) in enumerate(legend):
    put(cv, f"B{19+i}", a, f, fill=fill)
    put(cv, f"C{19+i}", b)
put(cv, "B25", "How to use", bold=True)
put(cv, "C25", "1) Pick a scenario on Inputs!C22.  2) Adjust cap rates on Portfolio column Q.  3) Read the Dashboard.")
put(cv, "B26", "Disclaimer", bold=True)
put(cv, "C26", "Educational project built from public disclosures. Some figures are derived or assumed (flagged in cell notes). Not investment advice.")
cv["C26"].alignment = Alignment(wrap_text=True)
cv.row_dimensions[26].height = 28

src = ws_new("Sources", "Sources & Notes", "All figures accessed December 2026.", {"A": 2, "B": 44, "C": 110})
srcs = [
    ("BIRET Q2 FY27 investor presentation", "https://files.brookfieldindiareit.in/Investor_Earnings_Presentation_Q2_2027_5a875fc11c.pdf"),
    ("BIRET FY26 Annual Report — properties at a glance", "https://webview.brookfieldindiareit.in/annualreportFY2026/properties-at-a-glance.html"),
    ("BIRET FY26 Annual Report — statutory section (units, NAV)", "https://webview.brookfieldindiareit.in/annualreportFY2026/pdf%20cutouts/statutory-section.pdf"),
    ("Q2 FY27 earnings summary (Quartr)", "https://quartr.com/events/brookfield-india-real-estate-trust-biret-q2-26-27_F4ayBTHS"),
    ("Q2 FY27 debt profile (Multibagg)", "https://www.multibagg.ai/market-pulse/articles/brookfield-india-reit-debt-maturity-ppt-cmvzmwdg8003i2vpedo9a92a2"),
    ("BIRET unit price (Business Standard)", "https://www.business-standard.com/markets/brookfield-india-real-estate-trust-share-price-75237.html"),
    ("52-week range (Shreni)", "https://shreni.in/company-profile/brookfield-indiareal"),
    ("Peer prices & market caps (SectorAlpha)", "https://www.sectoralpha.in/reits-in-india"),
    ("Embassy Q2 FY27 summary (Quartr)", "https://quartr.com/events/embassy-office-parks-reit-embassy-q2-26-27_oftThBAX"),
    ("Mindspace Q2 FY27 (Aurum PropTech)", "https://www.aurumproptech.in/pulse/media/mindspace-reit-q2-fy27-noi-rises-32-percent-to-rs-836-crore"),
    ("Knowledge Realty Q2 FY27 (Equitybulls)", "https://www.equitybulls.com/news/378404"),
    ("Nexus Select Q2 FY27 summary (Quartr)", "https://quartr.com/events/nexus-select-trust-nxst-q2-26-27_FMqWFKQf"),
    ("India 10Y G-sec yield (Wright Research)", "https://www.wrightresearch.in/stocks/india-10-year-bond-yield/"),
]
header(src, 5, 2, ["Source", "Link"])
for i, (a, b) in enumerate(srcs):
    put(src, f"B{6+i}", a)
    c = src.cell(row=6 + i, column=3, value=b)
    c.hyperlink = b
    c.font = Font(name=FONT, size=10, color="0563C1", underline="single")
r = 6 + len(srcs) + 1
put(src, f"B{r}", "Key modelling simplifications", bold=True)
notes = [
    "Economic interests below 100% (Ecoworld, Downtown Powai IT, G1, G2, NCP, GBKC) are applied to NOI and GAV; partner instruments sit inside the calibrated liabilities.",
    "Net liabilities at share are backed out so that valuer GAV at share less liabilities equals reported NAV — the model then revalues the assets with its own assumptions.",
    "Downtown Powai NOI split and NCP NOI allocation are derived (area × rent × occupancy; asset value), not disclosed.",
    "GBKC Floors NOI is a run-rate estimate; only ₹2 M was booked in Q2 FY27. The pending GBKC/Mumbai deal terms are not modelled beyond the asset already in GAV.",
    "Development pipeline (K1, N1, N2, Baytown, Ecoworld redevelopment) is excluded — upside to all methods.",
    "Net debt is held flat; cost of debt is constant. Rate risk: 87% of debt is floating.",
]
for i, n in enumerate(notes):
    put(src, f"B{r+1+i}", f"{i+1}.")
    put(src, f"C{r+1+i}", n)

# =====================================================================
# MARKET DATA (live feed target)
# =====================================================================
mk = ws_new("Market_Data", "Market Data Feed (auto-refreshed)",
            "Written by scripts/data_refresh.py from data/market_data.json. Do not edit by hand — edit the JSON or re-run the refresh.",
            {"A": 2, "B": 12, "C": 34, "D": 14, "E": 13, "F": 44, "G": 16})
header(mk, 5, 2, ["Key", "Item", "Value", "As of", "Source", "Status"])
feed = [
    ("BIRET", "Brookfield India REIT — last close (₹)", MD["prices"]["BIRET"], RS),
    ("BIRET_52H", "BIRET 52-week high (₹)", MD["biret_52w_high"], RS),
    ("BIRET_52L", "BIRET 52-week low (₹)", MD["biret_52w_low"], RS),
    ("EMBASSY", "Embassy Office Parks REIT (₹)", MD["prices"]["EMBASSY"], RS),
    ("MINDSPACE", "Mindspace Business Parks REIT (₹)", MD["prices"]["MINDSPACE"], RS),
    ("KRT", "Knowledge Realty Trust (₹)", MD["prices"]["KRT"], RS),
    ("NXST", "Nexus Select Trust (₹)", MD["prices"]["NXST"], RS),
    ("GSEC10Y", "India 10Y G-sec yield", MD["gsec_10y"], PCT2),
]
for i, (k, lab, rec, fmt) in enumerate(feed):
    r = 6 + i
    put(mk, f"B{r}", k)
    put(mk, f"C{r}", lab)
    put(mk, f"D{r}", rec["value"], BLUE, fmt)
    put(mk, f"E{r}", _d(rec["date"]), BLUE, DATE)
    put(mk, f"F{r}", rec["source"], SUB)
    st_ = rec["status"]
    put(mk, f"G{r}", st_, Font(name=FONT, size=10, bold=True, color="008000" if st_ == "ok" else "C00000"), align="center")
put(mk, "B15", "Last refresh run (IST)", bold=True)
_run = dt.datetime.fromisoformat(MD["run_utc"].replace("Z", "+00:00")) + dt.timedelta(hours=5, minutes=30)
put(mk, "D15", _run.strftime("%d-%b-%Y %I:%M %p IST"), BLUE)
put(mk, "B16", "Status legend: ok = fetched this run · stale = source date older than tolerance · kept = fetch failed, last good value retained · seed = manual starting value.", SUB)

order = ["Cover", "Dashboard", "Inputs", "Market_Data", "Portfolio", "NOI_Build", "NAV", "DCF", "FFO_DDM", "Comps", "Sensitivity", "Sources"]
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    ws.sheet_properties.tabColor = NAVY if ws.title in ("Cover", "Dashboard") else ("FFC000" if ws.title in ("Inputs", "Market_Data") else "8EA9DB")
for ws in wb.worksheets:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
wb.active = 1
from openpyxl.workbook.properties import CalcProperties
wb.calculation = CalcProperties(fullCalcOnLoad=True)
(ROOT / "model").mkdir(exist_ok=True)
OUT = ROOT / "model" / "BIRET_Valuation_Model.xlsx"
wb.save(OUT)
print("saved", OUT)
