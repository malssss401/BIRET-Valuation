"""2-page investment memo (PDF) + README charts, all numbers read from the recalculated model."""
from openpyxl import load_workbook
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from reportlab.lib.pagesizes import A4
from reportlab.platypus import (SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak, KeepTogether)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

LIB = "/usr/share/fonts/truetype/liberation/"
pdfmetrics.registerFont(TTFont("LS", LIB + "LiberationSans-Regular.ttf"))
pdfmetrics.registerFont(TTFont("LSB", LIB + "LiberationSans-Bold.ttf"))
pdfmetrics.registerFont(TTFont("LSI", LIB + "LiberationSans-Italic.ttf"))
pdfmetrics.registerFont(TTFont("LSBI", LIB + "LiberationSans-BoldItalic.ttf"))
from reportlab.lib.fonts import addMapping
addMapping("LS",0,0,"LS");addMapping("LS",1,0,"LSB");addMapping("LS",0,1,"LSI");addMapping("LS",1,1,"LSBI")

import datetime as dt
import re
import shutil
import subprocess
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
IMG = ROOT / "images"
IMG.mkdir(exist_ok=True)
(ROOT / "memo").mkdir(exist_ok=True)
wb = load_workbook(ROOT / "build" / "BIRET_Valuation_Model.xlsx", data_only=True)
MDS = wb["Market_Data"]
px_date = MDS["E6"].value
px_date = px_date.date() if isinstance(px_date, dt.datetime) else px_date
PXD = px_date.strftime("%d-%b-%Y")
I, D, F, N, DC, S, C = (wb[s] for s in ("Inputs", "Dashboard", "FFO_DDM", "NAV", "DCF", "Sensitivity", "Comps"))
cmp_ = I["C7"].value
tgt = D["D15"].value
up = D["D17"].value
view = D["D19"].value
methods = [(D.cell(r, 2).value, D.cell(r, 3).value, D.cell(r, 4).value, D.cell(r, 5).value, D.cell(r, 6).value) for r in range(8, 14)]
years = [F.cell(5, c).value for c in range(4, 15)]
dpu = [F.cell(17, c).value for c in range(4, 15)]
noi = [F.cell(6, c).value / 1000 for c in range(4, 15)]
affo = [F.cell(13, c).value / 1000 for c in range(4, 15)]

NAVY = "#1F3864"
plt.rcParams.update({"font.family": "Liberation Sans", "font.size": 9})

# football field
fig, ax = plt.subplots(figsize=(7.2, 2.7), dpi=200)
labs = [m[0] for m in methods][::-1]
lo = [min(m[1], m[3]) for m in methods][::-1]
rng = [abs(m[3] - m[1]) for m in methods][::-1]
ax.barh(labs, rng, left=lo, color=NAVY, height=0.55)
for y, (l, r_) in enumerate(zip(lo, rng)):
    ax.text(l - 3, y, f"{l:,.0f}", va="center", ha="right", fontsize=7.5, bbox=dict(fc="white", ec="none", pad=0.5))
    ax.text(l + r_ + 2, y, f"{l + r_:,.0f}", va="center", ha="left", fontsize=7.5)
ax.axvline(cmp_, color="#C00000", ls="--", lw=1)
ax.set_ylim(-0.6, len(labs) + 0.2)
ax.text(cmp_ - 1, len(labs) - 0.2, f"CMP Rs {cmp_:,.0f}", color="#C00000", fontsize=7.5, ha="right")
ax.axvline(tgt, color="#00863D", ls="-", lw=1.2)
ax.text(tgt + 1, len(labs) - 0.2, f"Target Rs {tgt:,.0f}", color="#00863D", fontsize=7.5, ha="left")
ax.set_xlim(260, 480)
ax.set_xlabel("Rs per unit")
for s in ("top", "right"):
    ax.spines[s].set_visible(False)
ax.tick_params(axis="y", labelsize=8)
plt.tight_layout()
plt.savefig(IMG / "football_field.png")
plt.close()

# NOI / DPU chart
fig, ax = plt.subplots(figsize=(7.2, 2.5), dpi=200)
xs = range(len(years))
ax.bar(xs, noi, color="#8EA9DB", label="NOI at share (Rs B)")
ax.bar(xs, affo, color=NAVY, width=0.45, label="AFFO (Rs B)")
ax.set_xticks(list(xs))
ax.set_xticklabels(years, fontsize=7.5)
ax.set_ylabel("Rs billion")
ax2 = ax.twinx()
ax2.plot(xs, dpu, color="#C00000", marker="o", ms=3, label="DPU (Rs, rhs)")
ax2.set_ylabel("DPU (Rs)")
h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, fontsize=7.5, loc="upper left", frameon=False)
for s in ("top",):
    ax.spines[s].set_visible(False)
    ax2.spines[s].set_visible(False)
plt.tight_layout()
plt.savefig(IMG / "noi_dpu.png")
plt.close()

# ---------------------------------------------------------------- PDF
st = {
    "h": ParagraphStyle("h", fontName="LSB", fontSize=15, textColor=colors.HexColor(NAVY), leading=18),
    "sub": ParagraphStyle("sub", fontName="LSI", fontSize=8.5, textColor=colors.HexColor("#595959"), leading=11),
    "h2": ParagraphStyle("h2", fontName="LSB", fontSize=10.5, textColor=colors.HexColor(NAVY), spaceBefore=6, spaceAfter=3),
    "b": ParagraphStyle("b", fontName="LS", fontSize=8.6, leading=11.4),
    "bl": ParagraphStyle("bl", fontName="LS", fontSize=8.6, leading=11.4, leftIndent=9, bulletIndent=0),
    "sm": ParagraphStyle("sm", fontName="LSI", fontSize=7, leading=9, textColor=colors.HexColor("#595959")),
}


def tbl(data, widths, bold_rows=(), align_right_from=1):
    t = Table(data, colWidths=widths)
    style = [("FONT", (0, 0), (-1, -1), "LS", 8),
             ("FONT", (0, 0), (-1, 0), "LSB", 8),
             ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
             ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
             ("ALIGN", (align_right_from, 0), (-1, -1), "RIGHT"),
             ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
             ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2)]
    for r in bold_rows:
        style += [("FONT", (0, r), (-1, r), "LSB", 8), ("BACKGROUND", (0, r), (-1, r), colors.HexColor("#E2EFDA"))]
    t.setStyle(TableStyle(style))
    return t


rs = lambda v: f"Rs {v:,.0f}"
units = I["C10"].value
mcap = I["C19"].value / 10
story = []
story.append(Paragraph("Brookfield India Real Estate Trust (NSE: BIRET)", st["h"]))
story.append(Paragraph(f"Independent valuation tear-sheet  |  Office REIT, India  |  Market data {PXD}  |  Fundamentals to 30-Sep-2026 (Q2 FY27)", st["sub"]))
story.append(Spacer(1, 5))
snap = [["Indicative view", "Blended target", f"CMP ({px_date.strftime('%d-%b-%y')})", "Upside", "FY28E yield", "P / NAV", "Implied cap @ CMP"],
        [view, rs(tgt), f"Rs {cmp_:,.2f}", f"{up:+.1%}", f"{F['E19'].value:.1%}", f"{cmp_ / I['C11'].value:.2f}x", f"{N['E37'].value:.2%}"]]
t = tbl(snap, [24 * mm, 24 * mm, 26 * mm, 20 * mm, 22 * mm, 20 * mm, 30 * mm], align_right_from=0)
t.setStyle(TableStyle([("ALIGN", (0, 0), (-1, -1), "CENTER"), ("FONT", (0, 1), (-1, 1), "LSB", 9.5)]))
story.append(t)
story.append(Spacer(1, 4))
story.append(Paragraph(
    f"Market cap Rs {mcap:,.0f} cr  |  {units:,.1f} M units  |  GAV Rs {I['C12'].value/1000:,.0f} B  |  Reported NAV Rs {I['C11'].value:,.2f}  |  "
    f"LTV {I['C16'].value:.1%}  |  Committed occupancy {I['C17'].value:.0%}  |  WALE {I['C18'].value:.1f} yrs  |  32.3 MSF across 13 assets", st["sm"]))

story.append(Paragraph("Investment thesis", st["h2"]))
thesis = [
    f"<b>Lease-up is the earnings engine.</b> Committed occupancy is {I['C17'].value:.0%} against management's ~96% FY27-end goal; "
    f"G2 (84%) and N2 (92%) carry most of the vacancy. Base case lifts DPU from Rs {dpu[0]:.2f} (FY27E) to Rs {dpu[1]:.2f} (FY28E), "
    f"a {D['I19'].value:.1%} DPU CAGR to FY32E.",
    f"<b>Ecoworld re-rated the portfolio.</b> The Bengaluru campus (87% interest, 7.1 MSF) is ~{N['H6'].value:.0%} of model asset value and "
    "lifted Q2 FY27 NOI 51% YoY; GCCs drove 51% of Q2 leasing at a 16% re-leasing spread.",
    f"<b>Valuation gap is real but explainable.</b> Units trade at {cmp_ / I['C11'].value:.2f}x reported NAV vs a "
    f"{C['E12'].value:.2f}x office-peer median. At CMP the market capitalises FY28E NOI at {N['E37'].value:.2%} vs "
    f"{N['E38'].value:.2%} implied by valuer marks: investors discount NCR/Kolkata exposure, partner minorities and SEZ vacancy.",
]
for x in thesis:
    story.append(Paragraph(x, st["bl"], bulletText="•"))

story.append(Paragraph("Valuation summary (Rs per unit)", st["h2"]))
vt = [["Method", "Low", "Base", "High", "Weight"]]
for m in methods:
    vt.append([m[0], rs(m[1]), rs(m[2]), rs(m[3]), f"{m[4]:.0%}" if m[4] else "—"])
vt.append(["Blended target (NAV / DCF / DDM weighted)", "", rs(tgt), "", "100%"])
story.append(tbl(vt, [70 * mm, 24 * mm, 24 * mm, 24 * mm, 20 * mm], bold_rows=(len(vt) - 1,)))
story.append(Spacer(1, 4))
story.append(Image(str(IMG / "football_field.png"), width=172 * mm, height=64 * mm))
story.append(Paragraph("NAV: FY28E NOI at share ÷ asset cap rates (6.5–9.0%). DCF: 10-year unlevered cash flows at share, "
                       f"{I['C29'].value:.2%} discount, {DC['E23'].value:.2%} exit cap. DDM: model DPU at Ke {I['C46'].value:.2%}, "
                       f"{I['C31'].value:.1%} terminal growth. Low/high = ±25 bps cap, ±50 bps discount rate / Ke.", st["sm"]))
story.append(PageBreak())

story.append(Paragraph("Forecast: NOI, AFFO and distributions (Base case)", st["h2"]))
story.append(Image(str(IMG / "noi_dpu.png"), width=172 * mm, height=60 * mm))
ft = [["Rs M", *years[:6]]]
for lab, r in [("NOI at share", 6), ("EBITDA", 8), ("Net interest", 9), ("FFO", 11), ("AFFO (≈ NDCF)", 13)]:
    ft.append([lab] + [f"{F.cell(r, c).value:,.0f}" for c in range(4, 10)])
ft.append(["DPU (Rs)"] + [f"{F.cell(17, c).value:,.2f}" for c in range(4, 10)])
ft.append(["Yield on CMP"] + [f"{F.cell(19, c).value:.1%}" for c in range(4, 10)])
story.append(tbl(ft, [40 * mm] + [22 * mm] * 6, bold_rows=(6,)))

story.append(Paragraph("Key assumptions (Base)", st["h2"]))
ka = [
    f"Stabilised occupancy {I['C24'].value:.1%} reached in {I['C25'].value:.0f} years; contractual escalation {I['C26'].value:.1%} p.a.; "
    f"{I['C27'].value:.0%} of the in-place-to-market rent gap captured over each asset's WALE.",
    f"FY27E NOI = Q2 FY27 run-rate. At-share net debt Rs {I['C37'].value/1000:,.0f} B at {I['C38'].value:.1%}, calibrated so FY27E DPU "
    f"(Rs {F['E24'].value:.2f}) matches the H1 FY27 run-rate (Rs {F['E25'].value:.2f}); payout {I['C39'].value:.0%} of NDCF.",
    f"Liabilities at share (Rs {N['E25'].value/1000:,.0f} B) backed out from valuer GAV at share less reported NAV, so every method "
    "revalues the same asset base on consistent claims.",
    "Excluded: development pipeline (K1/N1/N2 ~3.5–4 MSF, Baytown 0.6 MSF, Ecoworld redevelopment) and any new acquisitions — upside optionality.",
]
for x in ka:
    story.append(Paragraph(x, st["bl"], bulletText="•"))

story.append(Paragraph("Sensitivity: DCF value per unit (discount rate × exit cap)", st["h2"]))
hr = 17
sens = [["Disc. \\ Exit cap"] + [f"{S.cell(hr, c).value:.2%}" for c in range(3, 8)]]
for r in range(hr + 1, hr + 6):
    sens.append([f"{S.cell(r, 2).value:.2%}"] + [f"{S.cell(r, c).value:,.0f}" for c in range(3, 8)])
st_t = tbl(sens, [34 * mm] + [26 * mm] * 5, align_right_from=1)
st_t.setStyle(TableStyle([("FONT", (3, 3), (3, 3), "LSB", 8), ("BACKGROUND", (3, 3), (3, 3), colors.HexColor("#E2EFDA"))]))
story.append(st_t)

story.append(Paragraph("Risks and catalysts", st["h2"]))
rc = [["Risks", "Catalysts"],
      [Paragraph("Floating-rate debt (87%) in a rising-yield market (10Y G-sec {I['C43'].value:.2%}); SEZ de-notification and lease-up slippage at G2/N2; "
                 "Airtel Center WALE 0.6 yrs; partner minorities (50% in G1 and Downtown Powai IT) dilute economics; related-party acquisition pricing.", st["b"]),
       Paragraph("Occupancy reaching 96%; dividend share of DPU rising to ~38% after capital-reduction schemes (tax efficiency); "
                 "MAT savings Rs 100–110 cr p.a.; development starts at K1/N1/N2; NAV discount narrowing toward peers.", st["b"])]]
rt = Table(rc, colWidths=[86 * mm, 86 * mm])
rt.setStyle(TableStyle([("FONT", (0, 0), (-1, 0), "LSB", 8), ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(NAVY)),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("BOX", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF")),
                        ("INNERGRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#BFBFBF"))]))
story.append(rt)
story.append(Spacer(1, 6))
story.append(Paragraph(f"Sources: BIRET Q2 FY27 investor presentation and results; FY26 Annual Report; peer Q2 FY27 results; exchange prices to {PXD} (auto-refreshed). "
                       "Full source list and cell-level notes in the Excel model (Sources sheet). Prepared by [Your Name] as an independent educational project; "
                       "not investment advice and not affiliated with Brookfield.", st["sm"]))

doc = SimpleDocTemplate(str(ROOT / "memo" / "BIRET_Investment_Memo.pdf"), pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                        topMargin=14 * mm, bottomMargin=12 * mm, title="BIRET Valuation Tear-sheet")
doc.build(story)
print("memo built")


# ---------------------------------------------------------------- dashboard screenshot (optional)
def render_dashboard():
    soffice, pdftoppm = shutil.which("soffice"), shutil.which("pdftoppm")
    if not (soffice and pdftoppm):
        print("dashboard.png skipped (soffice/pdftoppm not available)")
        return
    tmp = ROOT / "build" / "render"
    tmp.mkdir(parents=True, exist_ok=True)
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(ROOT / "build" / "BIRET_Valuation_Model.xlsx")],
                   check=True, capture_output=True, timeout=180)
    subprocess.run([pdftoppm, "-r", "130", "-png", "-f", "2", "-l", "2", str(tmp / "BIRET_Valuation_Model.pdf"), str(tmp / "dash")],
                   check=True, capture_output=True, timeout=120)
    from PIL import Image as PImage
    page = sorted(tmp.glob("dash*.png"))[0]
    im = PImage.open(page)
    w, h = im.size
    im.crop((int(w * 0.06), int(h * 0.12), int(w * 0.92), int(h * 0.86))).save(IMG / "dashboard.png")
    print("dashboard.png rendered")


render_dashboard()

# ---------------------------------------------------------------- README auto-section
status = [MDS.cell(r, 7).value for r in range(6, 14)]
flag = "all feeds live" if all(x == "ok" for x in status) else f"{sum(x != 'ok' for x in status)} feed(s) not refreshed — see Market_Data sheet"
gen = (f"> **Base case:** blended value **₹{tgt:,.0f} / unit** vs CMP ₹{cmp_:,.2f} ({PXD}) → **{up:+.1%}** "
       f"({view.lower()}); FY28E distribution yield {F['E19'].value:.1%}; P/NAV {cmp_ / I['C11'].value:.2f}x; "
       f"implied cap rate at CMP {N['E37'].value:.2%}.  \n"
       f"> Market data auto-refreshed {str(MDS['D15'].value).replace('T', ' ')[:16]} UTC ({flag}). Fundamentals as at 30-Sep-2026 (Q2 FY27). "
       f"Educational project, not investment advice.\n\n"
       "| Method | Low | Base | High | Weight |\n|---|---:|---:|---:|---:|\n"
       + "".join(f"| {m[0]} | {m[1]:,.0f} | {m[2]:,.0f} | {m[3]:,.0f} | {(f'{m[4]:.0%}' if m[4] else '—')} |\n" for m in methods)
       + f"| **Blended target** | | **{tgt:,.0f}** | | 100% |\n")
readme = ROOT / "README.md"
txt = readme.read_text()
new = re.sub(r"<!-- AUTO:START -->.*?<!-- AUTO:END -->", f"<!-- AUTO:START -->\n{gen}<!-- AUTO:END -->", txt, flags=re.S)
readme.write_text(new)
print("README auto-section updated")
