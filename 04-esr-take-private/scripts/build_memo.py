"""Build the ESR take-private IC memo (Word). Usage: python build_memo.py <workdir> <out.docx>
Model outputs are read from the recalculated workbook and cases.json so the memo never drifts from the model."""
import json, sys
from openpyxl import load_workbook
from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

W, OUT = sys.argv[1], sys.argv[2]
CS = json.load(open(f"{W}/cases.json"))
meta = json.load(open(f"{W}/ESR_1821_TakePrivate_LBO_meta.json"))
wb = load_workbook(f"{W}/ESR_1821_TakePrivate_LBO.xlsx", data_only=True)
REG = meta["REG"]
def rv(k):
    sh, c = REG[k].split("!"); return wb[sh.strip("'")][c.replace("$", "")].value
def c(sh, ref): return wb[sh][ref].value
NAVY = RGBColor(0x1B, 0x36, 0x5D)
B, D, U = CS["Base"], CS["Downside"], CS["Upside"]
pct = lambda x: f"{x*100:.1f}%"
fx = lambda x: f"{x:.1f}x"

doc = Document()
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
for a in ("left_margin", "right_margin"): setattr(sec, a, Cm(2.0))
sec.top_margin, sec.bottom_margin = Cm(1.8), Cm(1.8)
st = doc.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(10)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
st.paragraph_format.space_after = Pt(4); st.paragraph_format.line_spacing = 1.08

def rule(p):
    pPr = p._p.get_or_add_pPr(); b = OxmlElement("w:pBdr"); e = OxmlElement("w:bottom")
    for k, v in (("w:val", "single"), ("w:sz", "6"), ("w:space", "1"), ("w:color", "1B365D")): e.set(qn(k), v)
    b.append(e); pPr.append(b)
def H(t):
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(9); p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(t.upper()); r.bold = True; r.font.size = Pt(11); r.font.color.rgb = NAVY; rule(p)
def P(t, bold_lead=None, size=10):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_lead: r = p.add_run(bold_lead + " "); r.bold = True; r.font.size = Pt(size)
    r = p.add_run(t); r.font.size = Pt(size); return p
def BL(t, lead=None):
    p = doc.add_paragraph(style="List Bullet"); p.paragraph_format.space_after = Pt(2)
    if lead: r = p.add_run(lead + " "); r.bold = True
    p.add_run(t); return p
def shade(cell, hexc):
    tcPr = cell._tc.get_or_add_tcPr(); s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexc); tcPr.append(s)
def T(rows, widths, note=None, total_rows=(), left=(0,)):
    t = doc.add_table(rows=len(rows), cols=len(rows[0])); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for j, w in enumerate(widths): t.columns[j].width = Cm(w)
    t.style = "Table Grid"
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            cl = t.cell(i, j); cl.width = Cm(widths[j]); cl.text = ""
            r = cl.paragraphs[0].add_run(str(v)); r.font.name = "Arial"; r.font.size = Pt(8.5)
            r._element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
            cl.paragraphs[0].paragraph_format.space_after = Pt(0)
            if j not in left: cl.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
            if i == 0: r.bold = True; r.font.color.rgb = RGBColor(255, 255, 255); shade(cl, "1B365D")
            elif i in total_rows: r.bold = True; shade(cl, "F2F2F2")
    # thin grey borders
    tblPr = t._tbl.tblPr; bd = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement(f"w:{e}"); x.set(qn("w:val"), "single"); x.set(qn("w:sz"), "4"); x.set(qn("w:color"), "BFBFBF"); bd.append(x)
    tblPr.append(bd)
    if not note:
        p = doc.add_paragraph(); p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = Pt(5)
    if note:
        p = doc.add_paragraph(); r = p.add_run(note); r.font.name = "Arial"; r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)
def FIG(path, cap):
    doc.add_picture(path, width=Cm(16.5)); doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    p = doc.add_paragraph(); r = p.add_run(cap); r.font.name = "Arial"; r.font.size = Pt(7.5); r.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

# footer
fp = sec.footer.paragraphs[0]; fr = fp.add_run("Student research prepared from public HKEXnews filings. Not investment advice.")
fr.font.name = "Arial"; fr.font.size = Pt(7); fr.font.color.rgb = RGBColor(0x60, 0x60, 0x60)

# ---- Title block
p = doc.add_paragraph(); r = p.add_run("Investment Committee Memorandum"); r.font.size = Pt(16); r.bold = True; r.font.color.rgb = NAVY
p.paragraph_format.space_after = Pt(0)
p = doc.add_paragraph(); r = p.add_run("ESR Group Limited (HKEX: 1821): take-private by scheme of arrangement at HK$13.00 per share"); r.font.size = Pt(11.5); r.italic = True
rule(p)
eqv, ev = rv("eqv"), rv("ev"); fme = rv("fmebitda_F")
bsi = B["bs_inv"][0]; fee_x = (ev - bsi) / fme  # price of the fee business once the property book is stripped out
T([["Item", "Detail", "Source"],
   ["Bidco / Offeror", "Consortium: Starwood, SSW Partners, Sixth Street, Warburg Pincus, QIA, with rolling shareholders", "JA p.1"],
   ["Consideration", "HK$13.00 cash per Scheme Share, or 1 unlisted EquityCo share (Share Alternative)", "JA p.2"],
   ["Equity value at offer", f"US${eqv:,.0f}m (HK${eqv*rv('fx_entry')/1000:,.1f}bn at HK${rv('fx_entry'):.2f}/US$)", "SD p.13"],
   ["Enterprise value", f"US${ev:,.0f}m; {fx(ev/fme)} FY24 FM EBITDA, or {fx(fee_x)} after deducting balance sheet investments at book", "SD p.13; AR24"],
   ["Premium", f"{pct(13/rv('p_undist')-1)} to undisturbed HK${rv('p_undist'):.2f}; {pct(13/rv('p_ltd')-1)} to last trading day", "JA p.11"],
   ["Timetable", "Rule 3.7: 13 May 2024. JA: 4 Dec 2024. Court Meeting: 13 Jun 2025. Effective: 30 Jun 2025. Delisted: 3 Jul 2025", "HKEXnews"],
   ["Model base case", f"Consortium MOIC {B['moic']:.2f}x, IRR {pct(B['irr'])} (FY29 exit at {B['exit_mult']:.2f}x)", "Model tab 08"]],
  [3.4, 10.6, 3.0], total_rows=(7,), left=(0, 1))

H("1. Recommendation")
P(f"We do not recommend participating as new-money equity on the terms modelled. At HK$13.00 the consortium pays {fx(ev/fme)} FY24 fund management EBITDA for a business with a FY24 reported net loss of US$726.3m and negative adjusted EBITDA. "
  f"That headline multiple includes US${bsi/1000:.1f}bn of balance sheet investments. Deduct them at book and the fee business alone is priced at {fx(fee_x)}, still above the IFA comparable median of 19.2x. "
  f"On our base case the consortium return is {pct(B['irr'])} with a {B['moic']:.2f}x MOIC. The exit multiple needed to return capital is {B['be_mult']:.1f}x, also above that median. "
  f"The trade works only if the platform recycles balance sheet assets at book value and fee AUM compounds faster than the last three years. That is our upside case: {U['moic']:.2f}x and {pct(U['irr'])}.")
P("The transaction itself was well constructed. The Rule 2.10 vote was never in doubt, the certain-funds package was sized to the cash take-up, and the Share Alternative let long-term holders roll at the same price. Our objection is to price and leverage, not to process.")

H("2. The business in one page")
P("ESR is an Asia-Pacific real asset manager. It earns fees on third-party capital (fund management), co-invests its own balance sheet alongside its funds, and historically developed logistics assets. The take-private thesis is to strip the platform back to fund management and sell the balance sheet.")
aum = rv("aum_F")
T([["US$m unless stated", "FY22", "FY23", "FY24", "Source"],
   ["Fee-related AUM (US$bn)", f"{rv('aum_D'):.1f}", f"{rv('aum_E'):.1f}", f"{rv('aum_F'):.1f}", "AR24 p.12"],
   ["Fund management EBITDA", f"{rv('fmebitda_D'):,.1f}", f"{rv('fmebitda_E'):,.1f}", f"{rv('fmebitda_F'):,.1f}", "Results FY24"],
   ["Reported EBITDA", f"{rv('ebitda_D'):,.1f}", f"{rv('ebitda_E'):,.1f}", f"({-rv('ebitda_F'):,.1f})", "Results FY24"],
   ["Adjusted EBITDA", f"{rv('adjebitda_D'):,.1f}", f"{rv('adjebitda_E'):,.1f}", f"({-rv('adjebitda_F'):,.1f})", "Results FY24"],
   ["Profit / (loss) for the year", f"{rv('np_D'):,.1f}", f"{rv('np_E'):,.1f}", f"({-rv('np_F'):,.1f})", "AR24"],
   ["Total assets", f"{rv('ta_D'):,.0f}", f"{rv('ta_E'):,.0f}", f"{rv('ta_F'):,.0f}", "AR24"],
   ["Net debt / total assets (gearing)", pct(rv('gear_D')), pct(rv('gear_E')), pct(rv('gear_F')), "AR24"]],
  [6.0, 2.2, 2.2, 2.2, 4.4], left=(0, 4), note="Figures linked from model tab 03_Hist_FS. FY24 losses include the USHT write-down (97.4) and Cromwell losses (147.7 and 65.3), bridged in tab 03.")
P("Fund management is the only consistently profitable segment. Everything below it in FY24 was a write-down, a disposal loss or a financing cost. A buyer is therefore paying for a fee stream and inheriting a balance sheet it intends to sell.")


H("3. How the deal happened")
dd = lambda k: rv(k).strftime("%d %b %Y")
T([["Date", "Event", "Source"],
   [dd("d_prenbo"), "Last trading day before the non-binding offer; close HK$8.35", "JA p.11"],
   [dd("d_r37"), "Rule 3.7 announcement of possible offer; undisturbed close HK$10.00 on 10 May", "R3.7 p.1"],
   [dd("d_ltd"), "Last trading day before firm offer; close HK$11.44", "JA p.78"],
   [dd("d_ja"), "Rule 3.5 Joint Announcement: HK$13.00 cash or Share Alternative", "JA p.1"],
   [dd("d_sd"), "Scheme Document despatched (529 pages)", "EF p.2"],
   [dd("d_cm"), "Court Meeting: 99.97% of votes cast in favour", "CM p.4"],
   [dd("d_eff"), "Scheme effective", "EF p.2"],
   [dd("d_delist"), "Listing withdrawn from HKEX", "EF p.3"],
   [dd("d_pay"), "Latest date for cash settlement", "EF p.3"]],
  [2.6, 11.4, 3.0], left=(0, 1))
P("The process took 14 months from the Rule 3.7 leak to delisting. The long gap between possible offer and firm offer is the reason the undisturbed price matters: the market moved from HK$10.00 to HK$11.44 while the consortium negotiated, so a premium quoted on the last trading day understates what holders received against the clean price.")

H("4. Valuation")
P(f"Figure 1 compares the offer with five reference ranges. Our sum-of-the-parts values fund management at the IFA comparables (CapitaLand Investment 19.2x, Charter Hall 13.1x, Goodman 33.3x; SD p.135) and the balance sheet at haircuts to book. The SOTP range is HK${c('04_SOTP','C42'):.2f} to HK${c('04_SOTP','D42'):.2f} with a midpoint of HK${rv('sotp_mid'):.2f}. The offer sits above every range except the RNAV reassessment of HK$13.16.")
FIG(f"{W}/chart1_football_field.png", "Figure 1. Valuation football field. Balance sheet haircuts are analyst inputs and are flagged as such in tab 04.")
P("Two points matter for IC. First, HK$13.00 is a full price for public holders: a 30.0% premium to undisturbed and equal to the six-month high. Second, the consortium is buying at the top of the range, so the return must come from operating change, not from entry discount.")

H("5. Structure, sources and uses")
P("The consortium funded the cash alternative with US$2,147m of new money (Starwood 600, SSW 235, Sixth Street 592, Warburg Pincus 520, QIA 200; SD p.75) and a certain-funds Offer Facility capped at US$1.5bn. Rolling shareholders contributed 2,190m shares via the Share Alternative: 1,640m from the consortium (SD p.76) and 550m from OMERS, SMBC and Mr. Marsh (SD p.27, p.90). Existing OpCo debt, perpetual securities and NCI stay in place.")
FIG(f"{W}/chart2_sources_uses_bridge.png", "Figure 2. Sources and uses at close, and the equity to enterprise value bridge. Sources less uses equals zero (tab 10, check 5).")
P(f"Pro forma net debt to FY24 FM EBITDA is {fx(B['lev'][0])}. That is not a conventional LBO leverage figure, because most of the debt sits against assets ESR intends to sell. It does mean the fee stream alone cannot service the capital structure: base case interest cover is {B['icr'][1]:.2f}x in FY25 and {B['icr'][2]:.2f}x in FY26 against our 1.5x test.")

H("6. Operating model and key assumptions")
a2 = wb["02_Assumptions"]
def row_of(k): return int("".join(ch for ch in REG[k].split("!")[1] if ch.isdigit()))
def f3(k, kind):
    r = row_of(k); vals = [a2[f"{col}{r}"].value for col in "EFG"]
    if kind == "%": return [pct(v) for v in vals]
    if kind == "bps": return [f"{v:.0f}" for v in vals]
    return [f"{v:.2f}x" for v in vals]
T([["Driver", "Downside", "Base", "Upside", "Basis"],
   ["Fee AUM growth p.a."] + f3("g_aum", "%") + ["Analyst; FY24 US$71.4bn"],
   ["Management fee (bps of Fee AUM)"] + f3("bps", "bps") + ["Base = FY24 actual"],
   ["Promote (bps of Fee AUM)"] + f3("promote", "bps") + ["FY24 nil"],
   ["FM EBITDA margin"] + f3("margin", "%") + ["Base = FY24 actual"],
   ["Asset recycling pace p.a."] + f3("recyc_case", "%") + ["US$2.7bn earmarked"],
   ["Disposal discount to book"] + f3("disc", "%") + ["FY24 C-REIT loss"],
   ["Revaluation of BS assets p.a."] + f3("reval", "%") + ["FY24 IP loss US$312m"],
   ["Exit EV / FM EBITDA"] + f3("mult_case", "x") + ["IFA comps min / median / avg"]],
  [5.2, 2.2, 2.2, 2.2, 5.2], left=(0, 4), note="Tab 02. Base case drivers are set equal to FY24 actuals where the filings allow it, so the base case is a no-change case, not a forecast of improvement.")
P(f"The base case holds the FY24 fee rate and margin flat and grows Fee AUM at {pct(rv('g_aum'))} a year. Fund management EBITDA rises from US${B['fm_ebitda'][0]:,.0f}m to US${B['fm_ebitda'][5]:,.0f}m by FY29. Balance sheet investments fall from US${B['bs_inv'][0]:,.0f}m to US${B['bs_inv'][5]:,.0f}m as 10% a year is sold at a 5% discount. Disposal proceeds sweep 75% of excess cash to the HoldCo term loan.")
P("Interest is charged on opening balances. This keeps the model free of circular references, at the cost of a small understatement of interest in years when debt rises. The downside case is the one where that matters, and it already fails.")
yrs = [f"FY{str(y)[2:]}" for y in B["years"][1:6]]
T([["Base case, US$m"] + yrs,
   ["FM EBITDA"] + [f"{v:,.0f}" for v in B["fm_ebitda"][1:6]],
   ["Net debt"] + [f"{v:,.0f}" for v in B["net_debt"][1:6]],
   ["Net debt / FM EBITDA"] + [fx(v) for v in B["lev"][1:6]],
   ["Interest cover (cash EBITDA / interest)"] + [f"{v:.2f}x" for v in B["icr"][1:6]],
   ["Covenant: ICR at least 1.5x"] + ["Breach" if v < 1.5 else "Pass" for v in B["icr"][1:6]],
   ["Closing cash"] + [f"{v:,.0f}" for v in B["cash"][1:6]]],
  [5.5, 2.3, 2.3, 2.3, 2.3, 2.3], left=(0,), note="Tab 07. Leverage covenant set at 25.0x net debt / FM EBITDA because OpCo debt is asset-backed; the ICR test is the binding one.", total_rows=(5,))
P("The base case breaches the interest cover test in the first two years. FY25 misses narrowly, at 1.495x before rounding. FY26 is the real gap. A lender would ask for an equity cure or a waiver. Either costs the consortium money that the returns table does not include.")

H("7. Returns")
T([["", "Downside", "Base", "Upside"],
   ["FM EBITDA FY29 (US$m)", f"{D['fm_ebitda'][5]:,.0f}", f"{B['fm_ebitda'][5]:,.0f}", f"{U['fm_ebitda'][5]:,.0f}"],
   ["Net debt / FM EBITDA FY29", fx(D['lev'][5]), fx(B['lev'][5]), fx(U['lev'][5])],
   ["Exit EV / FM EBITDA", fx(D['exit_mult']), fx(B['exit_mult']), fx(U['exit_mult'])],
   ["Exit equity per share (HK$)", f"{D['exit_ps']:.2f}", f"{B['exit_ps']:.2f}", f"{U['exit_ps']:.2f}"],
   ["Consortium MOIC", f"{D['moic']:.2f}x", f"{B['moic']:.2f}x", f"{U['moic']:.2f}x"],
   ["Consortium IRR (XIRR)", "Loss of capital" if D['moic'] == 0 else pct(D['irr']), pct(B['irr']), pct(U['irr'])],
   ["Break-even exit multiple", fx(D['be_mult']), fx(B['be_mult']), fx(U['be_mult'])],
   ["Liquidity test", "Shortfall FY29" if "SHORTFALL" in D['liq'] else "Pass", "Pass", "Pass"]],
  [6.2, 3.4, 3.4, 3.4], left=(0,), note="Cases switch on tab 02 (CHOOSE 1/2/3). Entry 30 Jun 2025, exit 31 Dec 2029. All cases are analyst projections, not management guidance.", total_rows=(5, 6))
# Value bridge, base case: equity at close to equity at exit. Every term is read from the model.
s8 = wb["08_Returns_Sensitivities"]
s5 = wb["05_Sources_Uses"]
lab = {str(r[0].value).strip(): r[1].value for w in (s5, s8) for r in w["B1:C120"] if r[0].value}
eq0, perp, nci = lab["EquityCo equity (new money + rollover)"], lab["Perpetual capital securities"], lab["Non-controlling interests"]
eq1, bs1, m1 = lab["Exit equity value to EquityCo"], lab["BS investments at exit, after haircut"], B["exit_mult"]
e0, e1, n0, n1 = B["fm_ebitda"][0], B["fm_ebitda"][5], B["net_debt"][0], B["net_debt"][5]
m0 = (eq0 + n0 + perp + nci - bsi) / e0
steps = [("Equity at close (new money and rollover)", eq0, "Tab 05"),
         ("FM EBITDA growth", (e1 - e0) * m0, f"US${e0:,.0f}m to US${e1:,.0f}m, at the {fx(m0)} entry multiple"),
         ("Lower exit multiple", (m1 - m0) * e1, f"{fx(m0)} in, {fx(m1)} out"),
         ("Balance sheet sold down and marked down", bs1 - bsi, f"US${bsi:,.0f}m at close to US${bs1:,.0f}m after exit haircut"),
         ("Net debt repaid", n0 - n1, f"US${n0:,.0f}m to US${n1:,.0f}m")]
assert abs(sum(v for _, v, _ in steps) - eq1) < 1, "value bridge does not tie to exit equity"
num = lambda v: f"{v:,.0f}" if v >= 0 else f"({-v:,.0f})"
P("The table below splits the base case loss into its parts.")
T([["Base case value bridge", "US$m", "How"]] + [[a, num(v), h] for a, v, h in steps] + [["Equity at exit, FY29", num(eq1), "Tab 08"]],
  [6.6, 2.4, 8.0], left=(0, 2), total_rows=(6,), note="Entry multiple here is pro forma capitalisation less balance sheet investments at book, divided by FY24 FM EBITDA. It excludes held-for-sale items, so it sits slightly below the 21.8x in section 1.")
P(f"The assets give up US${bsi - bs1:,.0f}m of value and only US${n0 - n1:,.0f}m of debt is repaid. Most of the gap, US${lab['BS investments at exit (book)'] - bs1:,.0f}m, is the haircut applied to what is still unsold at exit. Operating cash after interest and perpetual coupons adds little to the paydown. In a normal LBO, debt paydown builds equity. Here it is mostly assets being turned into cash at a discount.")
GR = json.load(open(f"{W}/ESR_1821_TakePrivate_LBO_grids.json")); gm = GR['meta']['g1']
g19 = GR['grids']['g1'][gm['side'].index(13.0)][gm['top'].index(19.0)]
FIG(f"{W}/chart3_deleveraging_irr_heatmap.png", "Figure 3. Leverage by case, and base case consortium IRR by entry price and exit multiple (Excel data table, tab 08).")
P(f"The heat map is the core of the case. At HK$13.00 the consortium needs an exit at about 23x FM EBITDA to make 0%. At the IFA median of 19x it loses {pct(-g19)} a year. Price discipline of HK$1.00 per share is worth roughly 2.5 points of IRR; one turn of exit multiple is worth about 1.3 points. Per 1% change the entry price has the larger effect. The exit multiple is still the bigger uncertainty, because it could plausibly land anywhere from 13x to 25x while the price is known on day one.")

P("Two further grids test the variables the consortium controls after close.")
G = GR["grids"]; M = GR["meta"]
T([["Rollover % \\ HK$ per US$"] + [f"{x:.2f}" for x in M["g2"]["top"]]] +
  [[f"{sd*100:.0f}%"] + [pct(v) for v in row] for sd, row in zip(M["g2"]["side"], G["g2"])],
  [5.0, 2.6, 2.6, 2.6, 2.6], left=(0,), note="Rollover holder IRR (HK$), base case. Rows: share of eligible holders electing the Share Alternative. Columns: HKD peg rate at exit. Tab 08.")
T([["Exit year \\ recycling pace"] + [pct(x) for x in M["g3"]["top"]]] +
  [[f"FY{str(int(y))[2:]}"] + [pct(v) for v in row] for y, row in zip(M["g3"]["side"], G["g3"])],
  [5.0, 2.3, 2.3, 2.3, 2.3, 2.3], left=(0,), note="Consortium IRR, base case. Recycling pace = share of opening balance sheet investments sold each year. Tab 08.")
P(f"The FX peg barely moves the answer: the full HKMA band is worth {abs(G['g2'][0][3]-G['g2'][0][0])*100:.1f} points of IRR. More rollover helps, because rolled equity replaces Offer Facility debt at 6.5%. Faster recycling helps most, but even selling 20% of the balance sheet a year leaves the FY29 IRR at {pct(G['g3'][1][4])}. Neither lever turns the base case positive at HK$13.00. Only a higher exit multiple does.")
H("What we would need to believe")
BL(f"Fee AUM compounds at 7% a year, against a fall from US$81bn to US$71.4bn between FY23 and FY24.", "Growth.")
BL("Promote income returns at around 10 bps of Fee AUM, against nil in FY24.", "Performance fees.")
BL("Balance sheet assets sell at book value, against a FY24 C-REIT seed sale that booked a US$106.1m loss.", "Exit pricing.")
BL(f"A buyer pays {U['exit_mult']:.1f}x FM EBITDA in FY29, the IFA comparables average, which is pulled up by Goodman at 33.3x.", "Exit multiple.")
P("The upside case needs all four at once.")

H("8. Takeovers Code and voting")
P(f"The scheme needed 75% in value of disinterested votes cast (Cayman s.86 and Rule 2.10(a)) and no more than 10% of all disinterested shares voting against (Rule 2.10(b)). The concert parties abstain. With 1,349m irrevocably undertaken shares and 104m under letters of support, the consortium entered the Court Meeting with {pct(1453115305/2553550703)} of the disinterested register already committed.")
P(f"A blocker needed {c('09_Rule210_Arbitrage','C31')/1e6:,.0f}m shares voted against, {pct(c('09_Rule210_Arbitrage','C32'))} of issued shares, costing about US${c('09_Rule210_Arbitrage','C34'):,.0f}m at the last trading price. Nobody assembled it. The actual vote was 99.97% for, with 0.02% of disinterested shares against (Court Meeting announcement, 13 Jun 2025).")
P(f"For an arbitrageur, buying at HK$11.44 on the last trading day earned a {pct(c('09_Rule210_Arbitrage','D51'))} gross spread over 224 days, or {pct(c('09_Rule210_Arbitrage','G51'))} annualised after a 4.5% carry and dealing costs. The spread compressed to 1.6% by the latest practicable date (tab 09).")

H("9. Key risks and mitigations")
risks = [
 ("FX mismatch.", "Equity is in US$ and the offer price in HK$, while the debt book is 30% SGD, 24% JPY, 11% RMB and only 13% USD (AR24 p.35). A strong US$ cuts the US$ value of non-US$ fee streams and assets. The HKD peg band (7.75 to 7.85) is small; the yen and renminbi are not.",
  "Match currency of debt to currency of assets at OpCo level. Hedge distributions, not asset values. Tab 02 runs the peg toggle; tab 08 runs rollover against FX."),
 ("C-REIT and capital recycling delay.", "The plan depends on selling balance sheet assets near book value. If buyers or C-REIT listings slow, cash stays trapped, debt is not repaid and interest cover stays below 1.5x.",
  "Underwrite base case at a 5% recycling discount and a slower pace; the grid on tab 08 shows the exit-year and recycling sensitivity. Pre-agree a fallback buyer pool among the consortium's own funds."),
 ("Perpetual coupon subordination.", "US$743m of perpetual securities pay 5.6% to 5.65% (AR24 p.239). They rank behind debt but ahead of the new equity, and coupons step up if not called. They take cash before the consortium does.",
  "Model the coupon as a cash cost every year (tab 07). Refinance or redeem at first call from disposal proceeds; never let a step-up trigger."),
 ("China property drag.", "Chinese logistics and data centre assets carry valuation risk, and FY24 already showed write-downs. Weak RMB and soft rents could force further losses and limit exit buyers.",
  "Prioritise China disposals early. Ring-fence China debt without recourse to HoldCo. Size the downside case on a falling fee AUM path."),
 ("HKEX post-deal exit liquidity.", "The obvious exit is a relisting, but the company was delisted because public markets valued it below HK$13.00. A sponsor-to-sponsor sale or a break-up may be the only routes, and both cap the multiple.",
  "Plan for exit through asset sales and a fund management sale, not an IPO. The base case exit multiple uses the IFA median, not a premium to it."),
]
T([["Risk", "Why it matters", "Mitigation"]] + [[a, b, m] for a, b, m in risks], [3.0, 7.2, 6.8], left=(0, 1, 2))
P("Bottom line: the scheme was a clean, well-run take-private for public shareholders, who received a full price. For the incoming equity, returns depend on asset sales the model cannot guarantee. We would participate only at a lower entry price or with a larger share of the fund management economics.")


H("Appendix: key data points")
T([["Data point", "Value", "Basis", "Source"],
   ["Cancellation Price", "HK$13.00", "Filing", "JA p.2"],
   ["Equity value / EV at offer", "US$7,078m / US$13,460m", "Filing", "SD p.13"],
   ["New money commitments", "US$2,146.7m", "Filing", "SD p.75"],
   ["Offer Facility drawn", "HK$10,275.3m", "Filing", "SD p.481"],
   ["Shares in issue (LPD)", "4,246,687,856", "Filing", "SD p.86"],
   ["FY24 FM EBITDA / Fee AUM", "US$277.5m / US$71.4bn", "Filing", "FY24 results"],
   ["Debt mix and maturities", "SGD 30%, JPY 24%, HKD 20%", "Filing", "AR24 p.35"],
   ["Perpetual coupons", "5.60% to 5.65%", "Filing", "AR24 p.239"],
   ["Transaction fees", "Not itemised; set to 0", "Assumption", "SD App. IV p.440-470"],
   ["Offer Facility all-in rate", "Not disclosed; 6.5% used", "Assumption", "SD p.91"]],
  [5.2, 4.6, 2.2, 5.0], left=(0, 1, 2, 3))

H("Appendix: sources")
P("All historical figures come from HKEXnews filings: Joint Announcement (4 Dec 2024), Scheme Document (21 May 2025, 529 pages), FY2024 Annual Results and Annual Report, Court Meeting and effectiveness announcements. Each input cell in the model carries a page citation in its Sources column. Items the filings do not disclose are filled yellow in the workbook with a note. Projections, haircuts and exit multiples are analyst assumptions, labelled as such.", size=9)
import datetime
cp = doc.core_properties
cp.author = cp.last_modified_by = "Sanchit Kamat"; cp.title = "ESR Group (1821): Investment Committee Memorandum"; cp.comments = ""
cp.created = cp.modified = datetime.datetime.now()
doc.save(OUT)
print("memo written", OUT)
