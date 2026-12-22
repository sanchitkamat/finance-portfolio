"""
ESR Group Ltd (HKEX:1821) take-private: LBO model builder.

Writes ESR_1821_TakePrivate_LBO.xlsx with openpyxl. Every output cell is a live
Excel formula. Hard-coded numbers are inputs only, each carrying a PDF page
citation in the Sources column. Items not found in the filings are left as 0
with a #FFF2CC fill and a note.

Citation key (PDF page numbers of the HKEXnews files, not printed folios):
  JA   Joint Announcement, 4 Dec 2024        (2024120402036.pdf)
  SD   Scheme Document, 22 May 2025          (2025052101197.pdf)
  RA   FY2024 Final Results, 25 Mar 2025     (2025032500604.pdf)
  AR24 Annual Report 2024, 29 Apr 2025       (2025042900601.pdf)
  AR23 Annual Report 2023, 24 Apr 2024       (2024042400430.pdf; incorporated by reference, SD p.236)
  R37  Rule 3.7 Announcement, 13 May 2024    (2024051300798.pdf)
  CM   Court Meeting / EGM results, 13 Jun 2025 (2025061301003.pdf)
  EF   Effective date / withdrawal, 2 Jul 2025  (2025070200013.pdf)
"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.formula import DataTableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.properties import CalcProperties
import datetime as dt

OUT = sys.argv[1] if len(sys.argv) > 1 else "ESR_1821_TakePrivate_LBO.xlsx"

NAVY, SLATE, GREY, BURG = "1B365D", "4A6572", "8C9AA6", "8B2635"
F_IN = "0000FF"; F_CALC = "000000"; F_LINK = "008000"
FILL_SUB = PatternFill("solid", fgColor="F2F2F2")
FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_VER = PatternFill("solid", fgColor="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
dbl = Side(style="double", color="000000")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)

NUM = '#,##0.0;(#,##0.0);"-"'
NUM0 = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.0"x";(0.0"x");"-"'
MOICF = '0.00"x";(0.00"x");"-"'
HKD = '0.00;(0.00);"-"'
HKD4 = '0.0000;(0.0000);"-"'
BPS = '0.0;(0.0);"-"'
DATE = 'dd-mmm-yyyy'
YR = '0'

FONT = "Arial"
SZ = 9

wb = Workbook()
wb.remove(wb.active)
REG = {}


def q(ws):
    return "'" + ws.title + "'"


def ref(ws, cell, absolute=True):
    c = "".join(ch for ch in cell if ch.isalpha())
    r = "".join(ch for ch in cell if ch.isdigit())
    return f"{q(ws)}!${c}${r}" if absolute else f"{q(ws)}!{c}{r}"


def reg(key, ws, cell):
    REG[key] = ref(ws, cell)
    return REG[key]


def R(key):
    return REG[key]


def put(ws, cell, value, fmt=None, kind=None, bold=False, italic=False, align=None, size=None, color=None):
    c = ws[cell]
    c.value = value
    if kind is None:
        if isinstance(value, str) and value.startswith("="):
            kind = "link" if "!" in value else "calc"
        elif isinstance(value, (int, float, dt.date)) and not isinstance(value, bool):
            kind = "input"
        else:
            kind = "text"
    col = {"input": F_IN, "calc": F_CALC, "link": F_LINK, "text": F_CALC}.get(kind, F_CALC)
    if color:
        col = color
    c.font = Font(name=FONT, size=size or SZ, color=col, bold=bold, italic=italic)
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    return c


def verify(ws, cell, note):
    ws[cell].fill = FILL_VER
    ws[cell].comment = Comment(note, "Model")


def header_bar(ws, row, c1, c2, text=None):
    for ci in range(c1, c2 + 1):
        cc = ws.cell(row, ci)
        cc.fill = FILL_HDR
        cc.font = Font(name=FONT, size=SZ, color="FFFFFF", bold=True)
        cc.alignment = Alignment(horizontal="center" if ci > c1 else "left", vertical="center")
    if text is not None:
        ws.cell(row, c1).value = text


def section(ws, row, text, c1=2, c2=12):
    header_bar(ws, row, c1, c2, text)


def _fc(f):
    try:
        v = f.color.rgb
        return v if isinstance(v, str) else F_CALC
    except Exception:
        return F_CALC


def subtotal_style(ws, row, c1, c2):
    for ci in range(c1, c2 + 1):
        ws.cell(row, ci).fill = FILL_SUB
        f = ws.cell(row, ci).font
        ws.cell(row, ci).font = Font(name=FONT, size=SZ, color=_fc(f), bold=True)


def total_style(ws, row, c1, c2):
    for ci in range(c1, c2 + 1):
        cc = ws.cell(row, ci)
        cc.fill = FILL_SUB
        cc.border = Border(top=thin, bottom=dbl)
        f = cc.font
        cc.font = Font(name=FONT, size=SZ, color=_fc(f), bold=True)


def grid(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cell = ws.cell(r, c)
            b = cell.border
            cell.border = Border(left=thin, right=thin, top=b.top if b.top and b.top.style else thin,
                                 bottom=b.bottom if b.bottom and b.bottom.style else thin)


def title(ws, text, sub):
    ws["B2"].value = text
    ws["B2"].font = Font(name=FONT, size=12, bold=True, color=NAVY)
    ws["B3"].value = sub
    ws["B3"].font = Font(name=FONT, size=8.5, italic=True, color=SLATE)


def setup(ws, widths, freeze="C5", landscape=True):
    ws.sheet_view.showGridLines = False
    for col, w in widths.items():
        ws.column_dimensions[col].width = w
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.oddFooter.left.text = "ESR Group (1821) take-private | Source: HKEXnews (1821); SFC Takeovers Code"
    ws.oddFooter.left.size = 7
    ws.oddFooter.right.text = "&A | Page &P of &N"
    ws.oddFooter.right.size = 7


def src(ws, cell, text):
    put(ws, cell, text, kind="text", italic=True, size=8, color=SLATE)


# ---------------------------------------------------------------------------
# Sheets (created in order)
# ---------------------------------------------------------------------------
S1 = wb.create_sheet("01_Cover")
S2 = wb.create_sheet("02_Assumptions")
S3 = wb.create_sheet("03_Hist_FS")
S4 = wb.create_sheet("04_SOTP")
S5 = wb.create_sheet("05_Sources_Uses")
S6 = wb.create_sheet("06_Operating_Model")
S7 = wb.create_sheet("07_Debt_Cash_Sweep")
S8 = wb.create_sheet("08_Returns_Sensitivities")
S9 = wb.create_sheet("09_Rule210_Arbitrage")
S10 = wb.create_sheet("10_Checks")

# ===========================================================================
# 08 driver override cells are referenced by 02, so reserve them first.
# ===========================================================================
OV = {"price": "E7", "mult": "E8", "roll": "E9", "fx": "E10", "year": "E11", "recyc": "E12"}
for k, c in OV.items():
    reg("ov_" + k, S8, c)

# ===========================================================================
# 02_Assumptions
# ===========================================================================
ws = S2
setup(ws, {"A": 2, "B": 46, "C": 10, "D": 13, "E": 13, "F": 13, "G": 13, "H": 58}, freeze="C5")
title(ws, "02 | Assumptions", "US$m unless stated. Blue = input, black = same-sheet formula, green = cross-sheet link. Yellow = not in the filings, my assumption.")
header_bar(ws, 4, 2, 8)
for c, t in zip("BCDEFGH", ["Item", "Unit", "Value / Live", "Downside", "Base", "Upside", "Source / note"]):
    ws[f"{c}4"].value = t

r = 6
section(ws, r, "SCENARIO AND FX CONTROLS", 2, 8); r += 1
put(ws, f"B{r}", "Case switch (1 = Downside, 2 = Base, 3 = Upside)"); put(ws, f"C{r}", "#")
put(ws, f"D{r}", 2, "0"); reg("case", ws, f"D{r}")
src(ws, f"H{r}", "Drives every CHOOSE() below")
dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=False)
ws.add_data_validation(dv); dv.add(f"D{r}")
r += 1
put(ws, f"B{r}", "HKD/USD peg toggle (1 = 7.75, 2 = 7.78, 3 = 7.80, 4 = 7.85)"); put(ws, f"C{r}", "#")
put(ws, f"D{r}", 3, "0"); reg("fx_sel", ws, f"D{r}")
dv2 = DataValidation(type="whole", operator="between", formula1="1", formula2="4")
ws.add_data_validation(dv2); dv2.add(f"D{r}")
src(ws, f"H{r}", "7.75 / 7.85 = HKMA convertibility band edges; 7.80 = rate used throughout SD (p.14, p.35)")
r += 1
put(ws, f"B{r}", "HKD per USD, live (exit conversion and HK$ display)"); put(ws, f"C{r}", "HK$/US$")
put(ws, f"D{r}", f'=IF({R("ov_fx")}="",CHOOSE(D{r-1},7.75,7.78,7.8,7.85),{R("ov_fx")})', HKD4); reg("fx", ws, f"D{r}")
src(ws, f"H{r}", "Overridden only by data-table driver on 08 (blank by default)")
r += 1
put(ws, f"B{r}", "HKD per USD, deal-agreed entry rate"); put(ws, f"C{r}", "HK$/US$")
put(ws, f"D{r}", 7.80, HKD4); reg("fx_entry", ws, f"D{r}")
src(ws, f"H{r}", "SD p.74: HK$13 converted at agreed US$1 = HK$7.80 for EquityCo subscription (US$1.67)")
r += 2

section(ws, r, "TRANSACTION TERMS (SOURCED)", 2, 8); r += 1
rows = [
    ("Cancellation Price, Cash Alternative (input)", "HK$/sh", 13.00, HKD, "price_in", "JA p.2, p.10; SD p.13"),
]
put(ws, f"B{r}", "Cancellation Price, Cash Alternative (input)"); put(ws, f"C{r}", "HK$/sh"); put(ws, f"D{r}", 13.00, HKD)
reg("price_in", ws, f"D{r}"); src(ws, f"H{r}", "JA p.2, p.10, p.73; Share Alternative = 1 EquityCo Share per Scheme Share (JA p.2)"); r += 1
put(ws, f"B{r}", "Cancellation Price used in model"); put(ws, f"C{r}", "HK$/sh")
put(ws, f"D{r}", f'=IF({R("ov_price")}="",D{r-1},{R("ov_price")})', HKD); reg("price", ws, f"D{r}")
src(ws, f"H{r}", "Equals input unless 08 data-table driver is set"); r += 1
for lab, unit, val, fmt, key, s in [
    ("Shares in issue, Latest Practicable Date (19 May 2025)", "shares", 4246687856, NUM0, "shares", "SD p.86 s.7(a)"),
    ("Shares in issue, Court Meeting date", "shares", 4247728123, NUM0, "shares_cm", "CM p.5 (1)"),
    ("Shares in issue, 31 Dec 2024 (RNAV basis)", "shares", 4245428349, NUM0, "shares_fy24", "SD p.238"),
    ("Outstanding Awards (Award Proposal at Cancellation Price)", "units", 13441140, NUM0, "awards", "SD p.86; Award price = Cancellation Price, SD p.9"),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", unit); put(ws, f"D{r}", val, fmt); reg(key, ws, f"D{r}"); src(ws, f"H{r}", s); r += 1
for lab, unit, val, fmt, key, s in [
    ("Rule 3.7 announcement date", "date", dt.date(2024, 5, 13), DATE, "d_r37", "R37 p.1-2"),
    ("Pre-NBO Date (last trading day before NBO)", "date", dt.date(2024, 4, 24), DATE, "d_prenbo", "SD p.25"),
    ("Last Trading Day before Joint Announcement", "date", dt.date(2024, 11, 28), DATE, "d_ltd", "JA p.78"),
    ("Joint Announcement (Rule 3.5) date", "date", dt.date(2024, 12, 4), DATE, "d_ja", "JA p.72"),
    ("Scheme Document date", "date", dt.date(2025, 5, 22), DATE, "d_sd", "EF p.2"),
    ("Court Meeting date", "date", dt.date(2025, 6, 13), DATE, "d_cm", "CM p.1-4"),
    ("Scheme Effective Date (entry date for returns)", "date", dt.date(2025, 6, 30), DATE, "d_eff", "EF p.2 (Cayman time)"),
    ("Withdrawal of listing", "date", dt.date(2025, 7, 3), DATE, "d_delist", "EF p.3"),
    ("Latest cash settlement date", "date", dt.date(2025, 7, 10), DATE, "d_pay", "EF p.3"),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", unit); put(ws, f"D{r}", val, fmt); reg(key, ws, f"D{r}"); src(ws, f"H{r}", s); r += 1
r += 1

section(ws, r, "REFERENCE PRICES (SOURCED)", 2, 8); r += 1
for lab, val, key, s in [
    ("Undisturbed close, 10 May 2024 (pre-Rule 3.7)", 10.00, "p_undist", "JA p.11; SD p.450"),
    ("Close on Pre-NBO Date, 24 Apr 2024", 8.35, "p_prenbo", "JA p.11"),
    ("Close on Last Trading Day, 28 Nov 2024", 11.44, "p_ltd", "JA p.11; SD p.450"),
    ("30-day average to Last Trading Day", 11.04, "p_30d", "JA p.11"),
    ("60-day average to Last Trading Day", 11.70, "p_60d", "JA p.11"),
    ("6-month low close before 3.7 to LTD (22 Mar 2024)", 7.45, "p_low", "JA p.12; SD p.450"),
    ("6-month high close (16 May 2024)", 13.00, "p_high", "JA p.12; SD p.450"),
    ("Close on Latest Practicable Date, 19 May 2025", 12.80, "p_lpd", "SD p.149, p.450"),
    ("Reassessed NAV per Share, 31 Dec 2024", 13.16, "p_rnav", "SD p.238"),
    ("Adjusted RNAV per Share (ex-perpetuals)", 11.79, "p_arnav", "SD p.133 (k)"),
    ("EquityCo Share value estimate: low (30% discount)", 9.10, "p_eq_lo", "SD p.483 (Morgan Stanley, App. V)"),
    ("EquityCo Share value estimate: high", 13.00, "p_eq_hi", "SD p.483"),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", "HK$/sh"); put(ws, f"D{r}", val, HKD); reg(key, ws, f"D{r}"); src(ws, f"H{r}", s); r += 1
r += 1

section(ws, r, "OPERATING DRIVERS (CASE-DEPENDENT; ANALYST ASSUMPTIONS UNLESS LINKED)", 2, 8); r += 1


def case_row(r, lab, unit, d, b, u, fmt, key, s, ver=None):
    put(ws, f"B{r}", lab); put(ws, f"C{r}", unit)
    for col, v in zip("EFG", (d, b, u)):
        put(ws, f"{col}{r}", v, fmt)
    put(ws, f"D{r}", f"=CHOOSE({R('case')},E{r},F{r},G{r})", fmt)
    ws[f"D{r}"].fill = FILL_SUB
    reg(key, ws, f"D{r}")
    src(ws, f"H{r}", s)
    if ver:
        for col in "EFG":
            verify(ws, f"{col}{r}", ver)
    return r + 1


# Placeholders for links to 03 that are created later: we know target cells by construction below.
case_row(r, "Fee-related AUM net growth p.a.", "%", -0.03, 0.03, 0.07, PCT, "g_aum",
         "Analyst. FY24 Fee AUM US$71.4bn (RA p.3); FY23 US$81bn (AR23 p.13). Capital raised FY24 US$5.4bn (RA p.6)"); r += 1
r_bps = r
case_row(r, "Management fee rate on average Fee AUM", "bps", 60.0, "=HIST_BPS", 68.0, BPS, "bps",
         "Base = FY24 FM revenue / avg Fee AUM (03). Down/Up analyst"); r += 1
case_row(r, "Promote fees on average Fee AUM", "bps", 0.0, 0.0, 10.0, BPS, "promote",
         "FY24 nil, FY23 US$182.3m (RA p.9). Upside analyst"); r += 1
r_marg = r
case_row(r, "Fund Management EBITDA margin", "%", 0.50, "=HIST_MARGIN", 0.60, PCT, "margin",
         "Base = FY24 FM EBITDA US$277.5m / FM revenue US$497.8m (RA p.2, p.9)"); r += 1
case_row(r, "Asset recycling pace (% of opening BS investments sold)", "%", 0.04, 0.10, 0.15, PCT, "recyc_case",
         "Analyst. US$2.7bn earmarked for sell-down vs US$7.4bn BS investments (RA p.7)"); r += 1
put(ws, f"B{r}", "Asset recycling pace used"); put(ws, f"C{r}", "%")
put(ws, f"D{r}", f'=IF({R("ov_recyc")}="",{R("recyc_case")},{R("ov_recyc")})', PCT); reg("recyc", ws, f"D{r}")
src(ws, f"H{r}", "Equals case value unless 08 data-table driver is set"); r += 1
case_row(r, "Disposal discount to book value", "%", 0.15, 0.05, 0.00, PCT, "disc",
         "Analyst. FY24 C-REIT seed sale booked US$106.1m revaluation loss (RA p.11)"); r += 1
case_row(r, "Co-investment / development capex (% of opening BS investments)", "%", 0.06, 0.05, 0.05, PCT, "coinv",
         "Analyst. FY24 IP additions + JV/FV injections = US$1,040m (RA p.24)"); r += 1
case_row(r, "Revaluation of BS investments p.a.", "%", -0.03, 0.00, 0.02, PCT, "reval",
         "Analyst. FY24 IP fair value loss US$312.1m (RA p.15)"); r += 1
r_yld = r
case_row(r, "Cash yield on BS investments (distributions + dividends)", "%", 0.025, "=HIST_YIELD", 0.035, PCT, "yield",
         "Base = FY24 distributions and dividends received / BS investments (03)"); r += 1
put(ws, f"B{r}", "Cash tax rate on FM EBITDA"); put(ws, f"C{r}", "%"); put(ws, f"D{r}", "=HIST_TAX", PCT); reg("tax", ws, f"D{r}"); r_tax = r
src(ws, f"H{r}", "FY24 income tax paid US$77.8m / FM EBITDA (RA p.24, p.2)"); r += 1
put(ws, f"B{r}", "PPE capex (% of FM revenue)"); put(ws, f"C{r}", "%"); put(ws, f"D{r}", "=HIST_CAPEX", PCT); reg("capex", ws, f"D{r}"); r_cpx = r
src(ws, f"H{r}", "FY24 PPE additions US$31.2m / FM revenue (RA p.24)"); r += 1
put(ws, f"B{r}", "Net working capital (% of change in FM revenue)"); put(ws, f"C{r}", "%"); put(ws, f"D{r}", 0.10, PCT); reg("nwc", ws, f"D{r}")
src(ws, f"H{r}", "Analyst"); r += 1
put(ws, f"B{r}", "Unallocated corporate costs"); put(ws, f"C{r}", "US$m"); put(ws, f"D{r}", 0, NUM); reg("corp", ws, f"D{r}")
verify(ws, f"D{r}", "[ASSUMPTION: RA p.26-28 segment note] Unallocated costs not separately disclosed in RA/AR; assumed 0")
src(ws, f"H{r}", "[ASSUMPTION: RA segment note] assumed 0"); r += 1
put(ws, f"B{r}", "Dividends to non-controlling interests p.a."); put(ws, f"C{r}", "US$m"); put(ws, f"D{r}", "=HIST_NCIDIV", NUM); reg("ncidiv", ws, f"D{r}"); r_nci = r
src(ws, f"H{r}", "Held at FY24 actual US$2.7m (RA p.25)"); r += 2

section(ws, r, "EXIT ASSUMPTIONS", 2, 8); r += 1
r_mult = r
case_row(r, "Exit EV / FM EBITDA multiple", "x", "=COMPS_MIN", "=COMPS_MED", "=COMPS_AVG", MULT, "mult_case",
         "IFA comps, Adj. EV/EBITDA at Last Trading Day: min / median / average (SD p.135-136)"); r += 1
put(ws, f"B{r}", "Exit multiple used"); put(ws, f"C{r}", "x")
put(ws, f"D{r}", f'=IF({R("ov_mult")}="",{R("mult_case")},{R("ov_mult")})', MULT); reg("mult", ws, f"D{r}"); r += 1
case_row(r, "Exit haircut to BS investment book value", "%", 0.25, 0.15, 0.05, PCT, "exit_hc", "Analyst"); r += 1
put(ws, f"B{r}", "Exit year (input; 2028-2030)"); put(ws, f"C{r}", "year"); put(ws, f"D{r}", 2029, YR); reg("year_in", ws, f"D{r}")
dv3 = DataValidation(type="whole", operator="between", formula1="2028", formula2="2030"); ws.add_data_validation(dv3); dv3.add(f"D{r}")
src(ws, f"H{r}", "Analyst"); r += 1
put(ws, f"B{r}", "Exit year used"); put(ws, f"C{r}", "year")
put(ws, f"D{r}", f'=IF({R("ov_year")}="",D{r-1},{R("ov_year")})', YR); reg("year", ws, f"D{r}"); r += 2

section(ws, r, "DEBT TERMS", 2, 8); r += 1
for lab, unit, val, fmt, key, s, ver in [
    ("Offer Facility commitment (certain funds)", "US$m", 1500, NUM, "fac_cap", "SD p.22, p.91 (MUFG, Mizuho, UOB; 18-month tenor)", None),
    ("Offer Facility minimum draw under scale-back", "US$m", 1000, NUM, "fac_floor", "SD p.77 (g)(i)", None),
    ("Offer Facility / HoldCo term loan all-in rate", "%", 0.065, PCT2, "r_fac", "[ASSUMPTION: SD p.91] pricing not disclosed; analyst assumption",
     "[ASSUMPTION: SD p.91] Offer Facility pricing is not disclosed. 6.5% is my assumption."),
    ("HoldCo term loan mandatory amortisation p.a. (% of original)", "%", 0.01, PCT, "amort", "Analyst. Assumes 18-month bridge termed out on same terms", None),
    ("FY25 stub factor for HoldCo interest (close 30 Jun 2025)", "x", 0.5, "0.00", "stub", "EF p.2 effective date", None),
    ("OpCo existing borrowings, weighted average cost", "%", 0.047, PCT2, "r_opco", "RA p.5, p.11 (4.7% FY24)", None),
    ("Share of OpCo debt refinanced at close", "%", 0.0, PCT, "refi_pct", "Analyst. Base: all OpCo debt rolls", None),
    ("Rate on refinanced OpCo tranche", "%", 0.055, PCT2, "r_refi", "Analyst", None),
    ("Revolving credit facility capacity", "US$m", 500, NUM, "rcf_cap", "Analyst. RA p.7: cash + committed facilities ~US$4.0bn", None),
    ("RCF drawn rate", "%", 0.055, PCT2, "r_rcf", "Analyst", None),
    ("Cash sweep (% of excess cash)", "%", 0.75, PCT, "sweep", "Analyst", None),
    ("Minimum cash balance", "US$m", 750, NUM, "mincash", "Analyst. FY24 cash US$914.0m incl. US$125.9m restricted (RA p.25)", None),
    ("Interest income on cash", "%", "=HIST_INTINC", PCT2, "r_cash", "FY24 interest received / average cash (RA p.24, p.21)", None),
    ("Perpetual capital securities distribution rate", "%", "=HIST_PERP", PCT2, "r_perp", "FY24 distributions paid US$42.1m / US$743.0m (RA p.25, p.22); coupons 5.60-5.65% (AR24 p.239)", None),
    ("Covenant test: max Net debt / FM EBITDA", "x", 25.0, MULT, "cov_lev", "Analyst test level, not a disclosed covenant",
     "[ASSUMPTION: AR24 note 25] Facility covenants not disclosed in filings. Test level is my assumption."),
    ("Covenant test: min ICR (cash EBITDA / gross interest)", "x", 1.5, MULT, "cov_icr", "Analyst test level, not a disclosed covenant",
     "[ASSUMPTION: AR24 note 25] Facility covenants not disclosed in filings. Test level is my assumption."),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", unit); put(ws, f"D{r}", val, fmt); reg(key, ws, f"D{r}"); src(ws, f"H{r}", s)
    if ver:
        verify(ws, f"D{r}", ver)
    if key == "r_cash":
        r_intinc = r
    if key == "r_perp":
        r_perp = r
    r += 1
r += 1
section(ws, r, "TRANSACTION FEES", 2, 8); r += 1
for lab, key, note in [
    ("Advisory, financing and other transaction fees", "fees", "[ASSUMPTION: SD Appendix IV, p.440-470] Offeror transaction costs not quantified in the filings. Assumed 0."),
    ("Offer Facility upfront / arrangement fee", "fac_fee", "[ASSUMPTION: SD p.91] Facility fees not disclosed. Assumed 0."),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", "US$m"); put(ws, f"D{r}", 0, NUM); reg(key, ws, f"D{r}")
    verify(ws, f"D{r}", note); src(ws, f"H{r}", note.split("]")[0] + "] assumed 0"); r += 1
A_LAST = r

# ===========================================================================
# 03_Hist_FS
# ===========================================================================
ws = S3
setup(ws, {"A": 2, "B": 52, "C": 8, "D": 12, "E": 12, "F": 12, "G": 52}, freeze="D6")
title(ws, "03 | Historical Financial Statements (IFRS, audited)", "US$m. FY22 from AR23 comparatives / SD App. I; FY23-FY24 from RA and SD App. I. Inputs in blue are transcribed from the filings.")
header_bar(ws, 5, 2, 7)
for c, t in zip("BCDEFG", ["Year ended 31 December", "", "FY22A", "FY23A", "FY24A", "Source"]):
    ws[f"{c}5"].value = t
YC = ["D", "E", "F"]
r = 7


def hrow(r, lab, vals, s, fmt=NUM, bold=False, key=None):
    put(ws, f"B{r}", lab, bold=bold)
    for c, v in zip(YC, vals):
        if v is None:
            continue
        put(ws, f"{c}{r}", v, fmt)
    src(ws, f"G{r}", s)
    if key:
        for c in YC:
            REG[f"{key}_{c}"] = ref(ws, f"{c}{r}")
    return r + 1


def frow(r, lab, ftmpl, s="", fmt=NUM, style=None, key=None):
    put(ws, f"B{r}", lab, bold=style is not None)
    for c in YC:
        put(ws, f"{c}{r}", ftmpl.replace("{c}", c), fmt)
    if s:
        src(ws, f"G{r}", s)
    if style == "sub":
        subtotal_style(ws, r, 2, 6)
    if style == "tot":
        total_style(ws, r, 2, 6)
    if key:
        for c in YC:
            REG[f"{key}_{c}"] = ref(ws, f"{c}{r}")
    return r + 1


section(ws, r, "INCOME STATEMENT", 2, 7); r += 1
IS = {}
IS["rev"] = r; r = hrow(r, "Revenue", [821.154, 871.326, 638.987], "SD p.234; RA p.19")
IS["cos"] = r; r = hrow(r, "Cost of sales", [-29.228, -59.796, -79.700], "SD p.234; RA p.19")
IS["gp"] = r; r = frow(r, "Gross profit", f"={{c}}{IS['rev']}+{{c}}{IS['cos']}", "Formula", style="sub")
IS["oth"] = r; r = hrow(r, "Other income and (losses)/gains, net", [510.173, 376.476, -257.909], "SD p.234; RA p.19")
IS["adm"] = r; r = hrow(r, "Administrative expenses", [-491.275, -460.498, -696.710], "SD p.234; RA p.19")
IS["fin"] = r; r = hrow(r, "Finance costs", [-222.415, -312.901, -314.090], "SD p.234; RA p.19")
IS["jv"] = r; r = hrow(r, "Share of profits/(losses) of JVs and associates", [226.716, -20.369, -37.589], "SD p.234; RA p.19")
IS["pbt"] = r; r = frow(r, "(Loss)/profit before tax", f"=SUM({{c}}{IS['gp']}:{{c}}{IS['jv']})", "Formula", style="sub", key="pbt")
IS["pbt_rep"] = r; r = hrow(r, "Memo: (loss)/profit before tax as reported", [815.125, 394.238, -747.011], "SD p.234")
IS["tax"] = r; r = hrow(r, "Income tax (expense)/credit", [-184.016, -126.182, 20.701], "SD p.234; RA p.19")
IS["np"] = r; r = frow(r, "(Loss)/profit for the year", f"={{c}}{IS['pbt']}+{{c}}{IS['tax']}", "Formula; RA p.2 FY24 net loss US$(726.3)m", style="tot", key="np")
IS["nci"] = r; r = hrow(r, "Attributable to non-controlling interests", [56.964, 37.207, -26.500], "SD p.234")
IS["own"] = r; r = frow(r, "Attributable to owners (PATMI)", f"={{c}}{IS['np']}-{{c}}{IS['nci']}", "Formula; SD p.234")
r += 1
section(ws, r, "IFRS TO NON-IFRS EBITDA BRIDGE", 2, 7); r += 1
EB = {}
EB["pbt"] = r; r = frow(r, "(Loss)/profit before tax", f"={{c}}{IS['pbt']}", "Link above")
EB["da"] = r; r = hrow(r, "Add: depreciation and amortisation", [47.863, 50.343, 50.287], "AR23 p.244; RA p.15")
EB["fc"] = r; r = frow(r, "Add: finance costs", f"=-{{c}}{IS['fin']}", "Link above")
EB["ii"] = r; r = hrow(r, "Less: interest income", [-16.867, -32.885, -32.929], "AR23 p.244; RA p.15")
EB["e"] = r; r = frow(r, "EBITDA (company definition)", f"=SUM({{c}}{EB['pbt']}:{{c}}{EB['ii']})", "Formula; RA p.2 FY24 US$(415.6)m", style="sub", key="ebitda")
EB["d1"] = r; r = hrow(r, "Changes in fair value of financial derivative assets", [-6.191, 4.146, 5.516], "AR23 p.244; RA p.15 (b)")
r = hrow(r, "Impairment of goodwill and other intangibles", [0, 29.167, 0], "AR23 p.244; RA p.15 (c)")
r = hrow(r, "Impairment of assets held for sale: Cromwell", [0, 0, 147.731], "RA p.10, p.15 (d)")
r = hrow(r, "Impairment of assets held for sale: ARA US Hospitality Trust", [0, 0, 97.411], "RA p.10, p.15 (e)")
r = hrow(r, "Share of fair value losses: Cromwell / certain associate", [40.531, 108.243, 65.295], "AR23 p.244; RA p.10, p.15 (d)")
r = hrow(r, "Share-based compensation", [26.543, 19.178, 15.151], "AR23 p.244; RA p.15 (f)")
r = hrow(r, "Transaction costs: ARA acquisition", [22.463, 0, 0], "AR23 p.244")
EB["d9"] = r; r = hrow(r, "Transaction costs: proposed privatisation", [0, 0, 4.835], "RA p.15 (g)")
EB["adj"] = r; r = frow(r, "Adjusted EBITDA", f"={{c}}{EB['e']}+SUM({{c}}{EB['d1']}:{{c}}{EB['d9']})", "Formula; RA p.2 FY24 US$(79.6)m", style="sub", key="adjebitda")
EB["adj_rep"] = r; r = hrow(r, "Memo: Adjusted EBITDA as reported", [1151.882, 885.331, -79.624], "AR23 p.244; RA p.15")
EB["fvip"] = r; r = hrow(r, "Less/(add): fair value changes on investment properties", [-195.431, -187.722, 312.076], "AR23 p.244; RA p.15 (i)")
EB["xip"] = r; r = frow(r, "Adjusted EBITDA excluding IP fair value", f"={{c}}{EB['adj']}+{{c}}{EB['fvip']}", "Formula; RA p.15", style="tot", key="adjxip")
r += 1
section(ws, r, "SEGMENT AND PLATFORM KPIs", 2, 7); r += 1
K = {}
K["aum"] = r; r = hrow(r, "Fee-related AUM, year end (US$bn)", [76, 81, 71.4], "FY22/FY23 AR23 p.13 chart labels (rounded); FY24 RA p.3", key="aum")
verify(ws, f"D{K['aum']}", "[ROUNDED: AR23 p.13] chart label, rounded to US$bn"); verify(ws, f"E{K['aum']}", "[ROUNDED: AR23 p.13] chart label, rounded; pre ARA Private Funds sale")
K["taum"] = r; r = hrow(r, "Total AUM, year end (US$bn)", [None, None, 141.7], "AR24 p.6 (incl. Associates, levered uncalled)")
K["fmrev"] = r; r = hrow(r, "Fund management segment revenue (Fee Income)", [713, 736.7, 497.8], "FY22 AR23 p.13 chart; FY23-24 RA p.9", key="fmrev")
verify(ws, f"D{K['fmrev']}", "[ROUNDED: AR23 p.13] chart label, rounded to US$m")
K["prom"] = r; r = hrow(r, "of which promote fees", [None, 182.3, 0], "RA p.9")
K["fme"] = r; r = hrow(r, "Fund Management EBITDA", [568, 578.828, 277.470], "FY22 AR23 p.13 chart; FY23-24 RA p.2", key="fmebitda")
verify(ws, f"D{K['fme']}", "[ROUNDED: AR23 p.13] chart label, rounded to US$m")
K["fmm"] = r; r = frow(r, "FM EBITDA margin", f"=IF({{c}}{K['fmrev']}=0,0,{{c}}{K['fme']}/{{c}}{K['fmrev']})", "Formula", fmt=PCT, key="fmmargin")
K["bps"] = r
put(ws, f"B{r}", "Fee rate on average Fee AUM (bps)")
put(ws, f"E{r}", f"=IF(D{K['aum']}+E{K['aum']}=0,0,E{K['fmrev']}/AVERAGE(D{K['aum']},E{K['aum']})/1000*10000)", BPS)
put(ws, f"F{r}", f"=IF(E{K['aum']}+F{K['aum']}=0,0,F{K['fmrev']}/AVERAGE(E{K['aum']},F{K['aum']})/1000*10000)", BPS)
src(ws, f"G{r}", "Formula. FY24 average distorted by ARA Private Funds exit (RA p.4 fn 2)"); r += 1
r = hrow(r, "Segment result: Fund management", [None, 574.7, 272.0], "RA p.11")
r = hrow(r, "Segment result: Investment", [None, 34.1, -560.1], "RA p.12")
r = hrow(r, "Segment result: New economy development", [None, 259.8, 9.0], "RA p.12")
K["dc"] = r; r = hrow(r, "Weighted average cost of debt", [None, 0.053, 0.047], "RA p.11", fmt=PCT)
r += 1

section(ws, r, "BALANCE SHEET", 2, 7); r += 1
B = {}
nca = [("Property, plant and equipment", [43.822, 51.536, 69.936]),
       ("Right-of-use assets", [30.999, 29.356, 37.703]),
       ("Investments in joint ventures and associates", [2955.816, 3381.555, 3080.997]),
       ("Financial assets at FVTPL (non-current)", [752.851, 802.820, 783.614]),
       ("Financial assets at FVOCI", [976.395, 1050.442, 901.785]),
       ("Investment properties", [3322.232, 3201.372, 2346.059]),
       ("Goodwill", [3455.498, 3469.442, 3350.314]),
       ("Other intangible assets", [1322.754, 1302.936, 1187.355]),
       ("Other non-current assets", [227.440, 362.291, 400.196]),
       ("Deferred tax assets", [101.276, 88.870, 84.135])]
keys = ["ppe", "rou", "jv", "fvtpl_nc", "fvoci", "ip", "gw", "intang", "onca", "dta"]
B["nca0"] = r
for (lab, v), k in zip(nca, keys):
    B[k] = r; r = hrow(r, lab, v, "AR23 p.128 (FY22); RA p.21 (FY23-24)", key="bs_" + k)
B["nca"] = r; r = frow(r, "Total non-current assets", f"=SUM({{c}}{B['nca0']}:{{c}}{r-1})", "Formula", style="sub")
ca = [("Trade receivables", [353.488, 532.861, 335.839], "tr"),
      ("Prepayments, other receivables and other assets", [414.758, 564.954, 755.492], "pre"),
      ("Financial assets at FVTPL (current)", [21.883, 34.494, 56.222], "fvtpl_c"),
      ("Cash and bank balances", [1806.915, 1001.568, 913.979], "cash"),
      ("Assets of disposal group held for sale", [413.247, 316.578, 519.338], "hfs_a")]
B["ca0"] = r
for lab, v, k in ca:
    B[k] = r; r = hrow(r, lab, v, "AR23 p.128 (FY22); RA p.21 (FY23-24)", key="bs_" + k)
B["ca"] = r; r = frow(r, "Total current assets", f"=SUM({{c}}{B['ca0']}:{{c}}{r-1})", "Formula", style="sub")
B["ta"] = r; r = frow(r, "TOTAL ASSETS", f"={{c}}{B['nca']}+{{c}}{B['ca']}", "Formula; RA p.18 FY24 US$14,823m", style="tot", key="ta")
cl = [("Bank and other borrowings (current)", [290.452, 899.884, 626.209], "debt_c"),
      ("Lease liabilities (current)", [10.403, 11.367, 10.000], "lease_c"),
      ("Trade payables, accruals and other payables", [403.492, 360.709, 327.862], "tp"),
      ("Contingent consideration payable (current)", [2.581, 6.746, 19.353], "cc_c"),
      ("Income tax payable", [108.068, 95.543, 61.341], "taxp"),
      ("Liabilities of disposal group held for sale", [264.721, 255.977, 269.510], "hfs_l")]
B["cl0"] = r
for lab, v, k in cl:
    B[k] = r; r = hrow(r, lab, v, "AR23 p.128 (FY22); RA p.22 (FY23-24)", key="bs_" + k)
B["cl"] = r; r = frow(r, "Total current liabilities", f"=SUM({{c}}{B['cl0']}:{{c}}{r-1})", "Formula", style="sub")
ncl = [("Deferred tax liabilities", [617.504, 580.838, 438.493], "dtl"),
       ("Bank and other borrowings (non-current)", [5206.178, 5079.669, 5522.113], "debt_nc"),
       ("Lease liabilities (non-current)", [23.785, 20.590, 33.156], "lease_nc"),
       ("Contingent consideration payable (non-current)", [0, 11.664, 47.001], "cc_nc"),
       ("Other non-current liabilities", [131.876, 139.334, 16.286], "oncl")]
B["ncl0"] = r
for lab, v, k in ncl:
    B[k] = r; r = hrow(r, lab, v, "AR23 p.129 (FY22); RA p.22 (FY23-24)", key="bs_" + k)
B["ncl"] = r; r = frow(r, "Total non-current liabilities", f"=SUM({{c}}{B['ncl0']}:{{c}}{r-1})", "Formula", style="sub")
B["tl"] = r; r = frow(r, "TOTAL LIABILITIES", f"={{c}}{B['cl']}+{{c}}{B['ncl']}", "Formula", style="tot")
eq = [("Issued capital", [4.422, 4.280, 4.245], "capital"),
      ("Perpetual capital securities", [742.701, 742.866, 743.017], "perp"),
      ("Equity component of convertible bonds", [48.501, 0, 0], "cb"),
      ("Other reserves", [8019.035, 7663.366, 6425.286], "res"),
      ("Non-controlling interests", [325.655, 318.242, 279.092], "nci")]
B["eq0"] = r
for lab, v, k in eq:
    B[k] = r; r = hrow(r, lab, v, "AR23 p.129 (FY22); RA p.22 (FY23-24)", key="bs_" + k)
B["te"] = r; r = frow(r, "TOTAL EQUITY", f"=SUM({{c}}{B['eq0']}:{{c}}{r-1})", "Formula; RA p.22 FY24 US$7,451.6m", style="tot", key="te")
B["chk"] = r; r = frow(r, "Check: assets less liabilities less equity", f"=ROUND({{c}}{B['ta']}-{{c}}{B['tl']}-{{c}}{B['te']},3)", "Must be zero", key="bschk")
r += 1
section(ws, r, "NET DEBT, PERPETUALS AND NCI SPLIT", 2, 7); r += 1
B["gross"] = r; r = frow(r, "Bank and other borrowings", f"={{c}}{B['debt_c']}+{{c}}{B['debt_nc']}", "Formula; RA p.18 FY24 US$6,148.3m", key="gross")
B["nd"] = r; r = frow(r, "Net debt (borrowings less cash and bank balances)", f"={{c}}{B['gross']}-{{c}}{B['cash']}", "Formula; RA p.18 FY24 US$5,234.3m", style="sub", key="nd")
B["gear"] = r; r = frow(r, "Gearing (net debt / total assets)", f"={{c}}{B['nd']}/{{c}}{B['ta']}", "Formula; RA p.2 FY24 35.3%", fmt=PCT, key="gear")
B["perp2"] = r; r = frow(r, "Perpetual capital securities (equity-classified, subordinated)", f"={{c}}{B['perp']}", "S$350m NC5 5.65%; S$300m 5.65%; S$350m 5.60% (AR24 p.239)")
B["nci2"] = r; r = frow(r, "Non-controlling interests", f"={{c}}{B['nci']}", "Link")
B["eqo"] = r; r = frow(r, "Equity attributable to ordinary shareholders (ex-perpetuals)", f"={{c}}{B['te']}-{{c}}{B['perp']}-{{c}}{B['nci']}", "Formula; SD p.59 FY24 NAV US$7,173m incl. perps")
r += 1
section(ws, r, "CASH FLOW STATEMENT", 2, 7); r += 1
C = {}
C["pbt"] = r; r = frow(r, "(Loss)/profit before tax", f"={{c}}{IS['pbt']}", "Link")
C["bwc"] = r; r = hrow(r, "Memo: operating cash flow before working capital", [336.628, 412.527, 132.093], "AR23 p.132; RA p.23")
C["nc"] = r; r = frow(r, "Non-cash and non-operating adjustments", f"={{c}}{C['bwc']}-{{c}}{C['pbt']}", "Derived from reported subtotal")
C["w1"] = r; r = hrow(r, "Change in trade receivables", [-156.608, -182.694, 181.872], "AR23 p.132; RA p.23")
r = hrow(r, "Change in prepayments and other receivables", [-71.952, -33.792, 5.487], "AR23 p.132; RA p.23")
C["w3"] = r; r = hrow(r, "Change in trade payables and accruals", [72.473, 28.458, 36.920], "AR23 p.132; RA p.23")
C["tax"] = r; r = hrow(r, "Income tax paid", [-108.542, -84.909, -77.786], "AR23 p.132; RA p.24", key="taxpaid")
C["o1"] = r; r = hrow(r, "Dividends received and disposals of FVTPL (operating)", [7.203, 3.197, 9.461], "AR23 p.132; RA p.24 (two lines summed in transcription)")
C["cfo"] = r; r = frow(r, "Net cash from operating activities", f"={{c}}{C['bwc']}+SUM({{c}}{C['w1']}:{{c}}{C['o1']})", "Formula", style="sub")
C["cfo_rep"] = r; r = hrow(r, "Memo: as reported", [79.202, 142.787, 288.047], "AR23 p.132; RA p.24")
inv = [("Additions of investment properties", [-782.925, -326.165, -425.707], "ipadd"),
       ("Capital injection in JVs and associates", [-415.950, -612.952, -425.056], "jvinj"),
       ("Capital injection in FVOCI assets", [-97.101, -120.371, -118.713], "fvociinj"),
       ("Capital injection in FVTPL assets", [-158.559, -64.925, -70.452], "fvtplinj"),
       ("Additions of property, plant and equipment", [-16.541, -16.670, -31.209], "ppeadd"),
       ("Disposal of investment properties", [314.462, 61.494, 296.749], "d_ip"),
       ("Disposal of subsidiaries", [295.198, 75.646, 113.131], "d_sub"),
       ("Disposal of assets held for sale", [0, 52.217, 262.957], "d_hfs"),
       ("Disposal of interests in JVs and associates", [44.189, 30.654, 0.747], "d_jv"),
       ("Disposal of FVOCI / FVTPL assets", [362.109, 22.224, 17.963], "d_fv"),
       ("Distributions from JVs and associates", [212.282, 111.910, 123.831], "dist_jv"),
       ("Distributions from FVTPL assets", [92.707, 27.963, 32.086], "dist_fv"),
       ("Dividend income from quoted financial assets", [39.509, 53.589, 55.106], "div_q"),
       ("Dividend income from unquoted financial assets", [93.586, 26.935, 21.181], "div_u"),
       ("Interest received", [16.098, 19.371, 17.554], "intrec")]
C["i0"] = r
for lab, v, k in inv:
    C[k] = r; r = hrow(r, lab, v, "AR23 p.133; RA p.24" + (" (FVOCI 16.376 + FVTPL 1.587 in FY24)" if k == "d_fv" else ""), key="cf_" + k)
C["cfi_rep"] = r; r = hrow(r, "Memo: net cash used in investing, as reported", [-170.627, -758.166, -178.919], "AR23 p.133; RA p.24")
C["ioth"] = r; r = frow(r, "Other investing items, net", f"={{c}}{C['cfi_rep']}-SUM({{c}}{C['i0']}:{{c}}{C['i0']+len(inv)-1})", "Derived from reported total")
C["cfi"] = r; r = frow(r, "Net cash from investing activities", f"=SUM({{c}}{C['i0']}:{{c}}{C['i0']+len(inv)-1})+{{c}}{C['ioth']}", "Formula", style="sub")
fin = [("Proceeds from bank and other borrowings", [2382.853, 1809.814, 1995.896], "borr"),
       ("Repayment of bank and other borrowings", [-1494.391, -835.550, -1466.162], "repay"),
       ("Interest on borrowings paid", [-237.771, -309.911, -330.432], "intpaid"),
       ("Distributions to perpetual securities holders", [-44.199, -41.755, -42.061], "perpdist"),
       ("Redemption of perpetual capital securities", [-218.802, 0, 0], "perpred"),
       ("Dividends to shareholders", [-70.777, -139.630, -67.375], "div"),
       ("Dividends to non-controlling interests", [-6.268, -38.889, -2.681], "ncidiv"),
       ("Shares repurchased", [-169.317, -217.770, -78.085], "buyback"),
       ("Proceeds from issuance of shares", [250.000, 0, 0], "issue"),
       ("Redemption of convertible bonds", [0, -349.200, 0], "cbred")]
C["f0"] = r
for lab, v, k in fin:
    C[k] = r; r = hrow(r, lab, v, "AR23 p.134; RA p.25", key="cf_" + k)
C["cff_rep"] = r; r = hrow(r, "Memo: net cash from financing, as reported", [405.068, -123.044, -113.173], "AR23 p.134; RA p.25")
C["foth"] = r; r = frow(r, "Other financing items, net", f"={{c}}{C['cff_rep']}-SUM({{c}}{C['f0']}:{{c}}{C['f0']+len(fin)-1})", "Derived from reported total")
C["cff"] = r; r = frow(r, "Net cash from financing activities", f"=SUM({{c}}{C['f0']}:{{c}}{C['f0']+len(fin)-1})+{{c}}{C['foth']}", "Formula", style="sub")
C["net"] = r; r = frow(r, "Net change in cash and cash equivalents", f"={{c}}{C['cfo']}+{{c}}{C['cfi']}+{{c}}{C['cff']}", "Formula", style="sub")
C["open"] = r; r = hrow(r, "Cash and cash equivalents, beginning of year", [1517.533, 1717.672, 924.938], "AR23 p.134; RA p.25")
C["fx"] = r; r = hrow(r, "Effect of FX rate changes", [-113.504, -54.311, -130.523], "AR23 p.134; RA p.25")
C["close"] = r; r = frow(r, "Cash and cash equivalents, end of year", f"={{c}}{C['open']}+{{c}}{C['net']}+{{c}}{C['fx']}", "Formula", style="tot")
C["close_rep"] = r; r = hrow(r, "Memo: as reported", [1717.672, 924.938, 790.370], "AR23 p.134; RA p.25")
C["chk"] = r; r = frow(r, "Check: CF tie-out (computed less reported closing cash)", f"=ROUND({{c}}{C['close']}-{{c}}{C['close_rep']},3)", "Must be zero", key="cfchk")
C["chk2"] = r; r = frow(r, "Check: CFO computed less reported", f"=ROUND({{c}}{C['cfo']}-{{c}}{C['cfo_rep']},3)", "Must be zero", key="cfochk")
r += 1
section(ws, r, "DERIVED FY24 DRIVERS (FEED 02_ASSUMPTIONS)", 2, 7); r += 1
D = {}
D["bsinv"] = r
put(ws, f"B{r}", "Recyclable BS investments (IP + JV/assoc + FVOCI + FVTPL + HFS net)")
put(ws, f"F{r}", f"=F{B['ip']}+F{B['jv']}+F{B['fvoci']}+F{B['fvtpl_nc']}+F{B['fvtpl_c']}+F{B['hfs_a']}-F{B['hfs_l']}", NUM)
src(ws, f"G{r}", "Formula (RA p.21-22)"); reg("h_bsinv", ws, f"F{r}"); r += 1
D["cashinc"] = r
put(ws, f"B{r}", "Cash income on BS investments (distributions + dividends)")
put(ws, f"F{r}", f"=F{C['dist_jv']}+F{C['dist_fv']}+F{C['div_q']}+F{C['div_u']}", NUM); src(ws, f"G{r}", "Formula (RA p.24)"); r += 1
put(ws, f"B{r}", "Cash yield on BS investments"); put(ws, f"F{r}", f"=F{D['cashinc']}/F{D['bsinv']}", PCT2); reg("h_yield", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Fee rate on average Fee AUM (bps)"); put(ws, f"F{r}", f"=F{K['bps']}", BPS); reg("h_bps", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "FM EBITDA margin"); put(ws, f"F{r}", f"=F{K['fmm']}", PCT); reg("h_margin", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Cash tax / FM EBITDA"); put(ws, f"F{r}", f"=-F{C['tax']}/F{K['fme']}", PCT); reg("h_tax", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "PPE capex / FM revenue"); put(ws, f"F{r}", f"=-F{C['ppeadd']}/F{K['fmrev']}", PCT); reg("h_capex", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Interest received / average cash"); put(ws, f"F{r}", f"=F{C['intrec']}/AVERAGE(E{B['cash']},F{B['cash']})", PCT2); reg("h_intinc", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Perpetual distributions paid / perpetuals"); put(ws, f"F{r}", f"=-F{C['perpdist']}/F{B['perp']}", PCT2); reg("h_perp", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Dividends to NCI"); put(ws, f"F{r}", f"=-F{C['ncidiv']}", NUM); reg("h_ncidiv", ws, f"F{r}"); r += 1
grid(ws, 7, r - 1, 4, 6)
REG["eqo_F"] = ref(S3, f"F{B['eqo']}")

# resolve placeholders in 02
for row in S2.iter_rows():
    for c in row:
        if isinstance(c.value, str):
            v = c.value
            v = v.replace("=HIST_BPS", "=" + R("h_bps")).replace("=HIST_MARGIN", "=" + R("h_margin"))
            v = v.replace("=HIST_YIELD", "=" + R("h_yield")).replace("=HIST_TAX", "=" + R("h_tax"))
            v = v.replace("=HIST_CAPEX", "=" + R("h_capex")).replace("=HIST_NCIDIV", "=" + R("h_ncidiv"))
            v = v.replace("=HIST_INTINC", "=" + R("h_intinc")).replace("=HIST_PERP", "=" + R("h_perp"))
            if v != c.value:
                c.value = v
                c.font = Font(name=FONT, size=SZ, color=F_LINK)

# ===========================================================================
# 04_SOTP
# ===========================================================================
ws = S4
setup(ws, {"A": 2, "B": 44, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 46}, freeze="C5")
title(ws, "04 | Sum-of-the-Parts Valuation vs HK$13.00 Cancellation Price", "US$m unless stated. FY24 balance sheet. Haircuts and multiple selection are analyst inputs; comps are as disclosed by the IFA.")
r = 5
section(ws, r, "IFA COMPARABLE COMPANIES (ADJ. EV/EBITDA, TTM)", 2, 9); r += 1
header_bar(ws, r, 2, 9)
for c, t in zip("BCDEFGHI", ["Company", "Ticker", "Mkt cap LTD", "Adj P/E LTD", "Adj EV/EBITDA LTD", "Mkt cap LPD", "Adj EV/EBITDA LPD", "Source"]):
    ws[f"{c}{r}"].value = t
r += 1
comps0 = r
for name, tic, mc1, pe1, ev1, mc2, ev2 in [
    ("CapitaLand Investment", "CLI SP", 10165, 26.26, 19.23, 9747, 12.84),
    ("Charter Hall Group", "CHC AU", 4872, 20.90, 13.07, 5491, 15.05),
    ("Goodman Group", "GMG AU", 47495, 35.66, 33.25, 41470, 29.90)]:
    put(ws, f"B{r}", name); put(ws, f"C{r}", tic)
    put(ws, f"D{r}", mc1, NUM0); put(ws, f"E{r}", pe1, MULT); put(ws, f"F{r}", ev1, MULT); put(ws, f"G{r}", mc2, NUM0); put(ws, f"H{r}", ev2, MULT)
    src(ws, f"I{r}", "SD p.135-136 (IFA Table 9); LTD 28 Nov 2024, LPD 19 May 2025"); r += 1
comps1 = r - 1
for lab, fn in [("Minimum", "MIN"), ("Median", "MEDIAN"), ("Average", "AVERAGE"), ("Maximum", "MAX")]:
    put(ws, f"B{r}", lab, bold=True)
    for c in "EFH":
        put(ws, f"{c}{r}", f"={fn}({c}{comps0}:{c}{comps1})", MULT)
    subtotal_style(ws, r, 2, 8)
    reg("comps_" + fn.lower()[:3], ws, f"F{r}")
    r += 1
src(ws, f"I{r-4}", "IFA reported LTD avg 21.85x, median 19.23x (SD p.136)")
grid(ws, comps0, r - 1, 2, 8)
r += 1
put(ws, f"B{r}", "Implied EV / FY24 FM EBITDA at HK$13.00 (SD EV US$13,460m)")
r_impl = r; r += 2

# resolve comps placeholders in 02
for row in S2.iter_rows():
    for c in row:
        if isinstance(c.value, str) and "COMPS_" in c.value:
            c.value = c.value.replace("=COMPS_MIN", "=" + R("comps_min")).replace("=COMPS_MED", "=" + R("comps_med")).replace("=COMPS_AVG", "=" + R("comps_ave"))
            c.font = Font(name=FONT, size=SZ, color=F_LINK)

section(ws, r, "SUM-OF-THE-PARTS", 2, 9); r += 1
header_bar(ws, r, 2, 9)
for c, t in zip("BCDEFGHI", ["Component", "Book / metric", "Haircut low", "Haircut mid", "Haircut high", "Value low", "Value mid", "Value high"]):
    ws[f"{c}{r}"].value = t
ws[f"I{r}"].value = "Value high"
# Re-layout: B label, C metric, D/E/F haircut or multiple, G/H/I values. Source in J.
ws.column_dimensions["J"].width = 44
header_bar(ws, r, 2, 10)
for c, t in zip("BCDEFGHIJ", ["Component", "FY24 metric", "Low", "Mid", "High", "Value low", "Value mid", "Value high", "Source / basis"]):
    ws[f"{c}{r}"].value = t
r += 1
SO = {}
# Fund management
SO["fm"] = r
put(ws, f"B{r}", "Fund Management: FY24 FM EBITDA x EV/EBITDA")
put(ws, f"C{r}", "=" + R("fmebitda_F"), NUM)
put(ws, f"D{r}", "=" + R("comps_min"), MULT); put(ws, f"E{r}", "=" + R("comps_med"), MULT); put(ws, f"F{r}", "=" + R("comps_ave"), MULT)
for vc, mc in zip("GHI", "DEF"):
    put(ws, f"{vc}{r}", f"=$C{r}*{mc}{r}", NUM)
src(ws, f"J{r}", "RA p.2; multiples = IFA comps min / median / average"); r += 1
inv_items = [("Investment properties", "bs_ip_F", (0.20, 0.10, 0.00), "RA p.21; haircut analyst"),
             ("Investments in JVs and associates", "bs_jv_F", (0.30, 0.20, 0.10), "RA p.21; haircut analyst"),
             ("Financial assets at FVOCI", "bs_fvoci_F", (0.15, 0.05, 0.00), "RA p.21; haircut analyst"),
             ("Financial assets at FVTPL (non-current)", "bs_fvtpl_nc_F", (0.15, 0.05, 0.00), "RA p.21; haircut analyst"),
             ("Financial assets at FVTPL (current)", "bs_fvtpl_c_F", (0.10, 0.00, 0.00), "RA p.21; haircut analyst")]
SO["inv0"] = r
for lab, k, hc, s in inv_items:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", "=" + R(k), NUM)
    for c, h in zip("DEF", hc):
        put(ws, f"{c}{r}", h, PCT)
    for vc, hcol in zip("GHI", "DEF"):
        put(ws, f"{vc}{r}", f"=$C{r}*(1-{hcol}{r})", NUM)
    src(ws, f"J{r}", s); r += 1
put(ws, f"B{r}", "Held-for-sale disposal group, net (incl. Cromwell)")
put(ws, f"C{r}", f"={R('bs_hfs_a_F')}-{R('bs_hfs_l_F')}", NUM)
for c, h in zip("DEF", (0.10, 0.00, 0.00)):
    put(ws, f"{c}{r}", h, PCT)
for vc, hcol in zip("GHI", "DEF"):
    put(ws, f"{vc}{r}", f"=$C{r}*(1-{hcol}{r})", NUM)
src(ws, f"J{r}", "RA p.13, p.21-22 (net US$249.8m)"); r += 1
put(ws, f"B{r}", "Land bank / land use rights at haircut NAV")
put(ws, f"C{r}", 0, NUM); verify(ws, f"C{r}", "[ASSUMPTION: AR24 note 21 / note 23] Land use right prepayments not split out on the face of the balance sheet; assumed 0 to avoid double count with IP and prepayments.")
for c, h in zip("DEF", (0.30, 0.20, 0.10)):
    put(ws, f"{c}{r}", h, PCT)
for vc, hcol in zip("GHI", "DEF"):
    put(ws, f"{vc}{r}", f"=$C{r}*(1-{hcol}{r})", NUM)
src(ws, f"J{r}", "[ASSUMPTION: AR24 notes 21, 23] assumed 0"); r += 1
SO["inv1"] = r - 1
SO["gav"] = r
put(ws, f"B{r}", "Gross asset value", bold=True)
for c in "GHI":
    put(ws, f"{c}{r}", f"=SUM({c}{SO['fm']}:{c}{SO['inv1']})", NUM)
subtotal_style(ws, r, 2, 9); r += 1
SO["debt"] = r; put(ws, f"B{r}", "Less: bank and other borrowings")
for c in "GHI":
    put(ws, f"{c}{r}", "=-" + R("gross_F"), NUM)
src(ws, f"J{r}", "RA p.18 (HFS borrowings sit inside HFS net)"); r += 1
SO["cash"] = r; put(ws, f"B{r}", "Add: cash and bank balances")
for c in "GHI":
    put(ws, f"{c}{r}", "=" + R("bs_cash_F"), NUM)
src(ws, f"J{r}", "RA p.21"); r += 1
SO["perp"] = r; put(ws, f"B{r}", "Less: perpetual capital securities")
for c in "GHI":
    put(ws, f"{c}{r}", "=-" + R("bs_perp_F"), NUM)
src(ws, f"J{r}", "RA p.22"); r += 1
SO["nci"] = r; put(ws, f"B{r}", "Less: non-controlling interests")
for c in "GHI":
    put(ws, f"{c}{r}", "=-" + R("bs_nci_F"), NUM)
src(ws, f"J{r}", "RA p.22"); r += 1
SO["eq"] = r; put(ws, f"B{r}", "Implied equity value (US$m)", bold=True)
for c in "GHI":
    put(ws, f"{c}{r}", f"=SUM({c}{SO['gav']}:{c}{SO['nci']})", NUM)
total_style(ws, r, 2, 9); r += 1
SO["ps_us"] = r; put(ws, f"B{r}", "Implied equity per share (US$)")
for c in "GHI":
    put(ws, f"{c}{r}", f"={c}{SO['eq']}*1000000/{R('shares')}", HKD)
src(ws, f"J{r}", "Shares: SD p.86"); r += 1
SO["ps_hk"] = r; put(ws, f"B{r}", "Implied equity per share (HK$)", bold=True)
for c in "GHI":
    put(ws, f"{c}{r}", f"={c}{SO['ps_us']}*{R('fx')}", HKD)
subtotal_style(ws, r, 2, 9)
for c, k in zip("GHI", ["sotp_lo", "sotp_mid", "sotp_hi"]):
    reg(k, ws, f"{c}{r}")
r += 1
put(ws, f"B{r}", "Cancellation Price premium / (discount) to SOTP")
for c in "GHI":
    put(ws, f"{c}{r}", f"={R('price')}/{c}{SO['ps_hk']}-1", PCT)
r += 1
grid(ws, SO["fm"], r - 1, 3, 9)
r += 1
put(ws, f"C{r_impl}", f"=({R('price')}*{R('shares')}/1000000/{R('fx_entry')}+{R('gross_F')}+131+{R('bs_perp_F')}+{R('bs_nci_F')}-{R('bs_cash_F')}-5)/{R('fmebitda_F')}", MULT)
# Replace the hardcoded HFS adjustments with input cells for transparency
put(ws, f"B{r}", "Memo inputs for EV bridge: borrowings in HFS group"); put(ws, f"C{r}", 131, NUM); src(ws, f"J{r}", "SD p.14 note (2)"); hfs_d = r; r += 1
put(ws, f"B{r}", "Memo inputs for EV bridge: cash in HFS group"); put(ws, f"C{r}", 5, NUM); src(ws, f"J{r}", "SD p.14 note (3)"); hfs_c = r; r += 1
reg("hfs_debt", ws, f"C{hfs_d}"); reg("hfs_cash", ws, f"C{hfs_c}")
put(ws, f"C{r_impl}", f"=({R('price')}*{R('shares')}/1000000/{R('fx_entry')}+{R('gross_F')}+C{hfs_d}+{R('bs_perp_F')}+{R('bs_nci_F')}-{R('bs_cash_F')}-C{hfs_c})/{R('fmebitda_F')}", MULT)
src(ws, f"J{r_impl}" if False else f"D{r_impl}", "SD p.13 EV bridge rebuilt; IFA cites 57.91x on Adj. EBITDA at LPD (SD p.136)")
reg("impl_mult", ws, f"C{r_impl}")
r += 1
section(ws, r, "FOOTBALL FIELD INPUTS (HK$ PER SHARE)", 2, 9); r += 1
header_bar(ws, r, 2, 5)
for c, t in zip("BCDE", ["Reference", "Low", "High", "Source"]):
    ws[f"{c}{r}"].value = t
r += 1
FF0 = r
for lab, lo, hi, s in [
    ("SOTP (comps min to average)", "=" + R("sotp_lo"), "=" + R("sotp_hi"), "This tab"),
    ("EquityCo Share estimate (Morgan Stanley)", "=" + R("p_eq_lo"), "=" + R("p_eq_hi"), "SD p.483"),
    ("Adjusted RNAV to Reassessed NAV", "=" + R("p_arnav"), "=" + R("p_rnav"), "SD p.133, p.238"),
    ("30-day to 60-day average to Last Trading Day", "=" + R("p_30d"), "=" + R("p_60d"), "JA p.11"),
    ("6-month trading range before 3.7 announcement", "=" + R("p_low"), "=" + R("p_high"), "JA p.12"),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", lo, HKD); put(ws, f"D{r}", hi, HKD); src(ws, f"E{r}", s); r += 1
FF1 = r - 1
reg("ff0", ws, f"B{FF0}")
grid(ws, FF0, FF1, 2, 4)
SOTP_ROWS = (FF0, FF1)

# ===========================================================================
# 05_Sources_Uses
# ===========================================================================
ws = S5
setup(ws, {"A": 2, "B": 50, "C": 16, "D": 14, "E": 14, "F": 14, "G": 50}, freeze="C5")
title(ws, "05 | Sources & Uses and Pro Forma Capitalisation", "Share counts per SD; HK$ consideration converted at the deal-agreed HK$7.80 (SD p.74). Scale-back per SD p.77.")
r = 5
section(ws, r, "ELECTION SLIDER", 2, 7); r += 1
put(ws, f"B{r}", "Share Alternative take-up by other eligible Disinterested Shareholders (0-100%)")
put(ws, f"C{r}", 0.0, PCT); reg("roll_in", ws, f"C{r}")
dv4 = DataValidation(type="decimal", operator="between", formula1="0", formula2="1"); ws.add_data_validation(dv4); dv4.add(f"C{r}")
src(ws, f"G{r}", "Analyst input. Base 0% matches SD p.87-88 and App. V p.482 assumption"); r += 1
put(ws, f"B{r}", "Take-up used"); put(ws, f"C{r}", f'=IF({R("ov_roll")}="",C{r-1},{R("ov_roll")})', PCT); reg("roll", ws, f"C{r}"); r += 2

section(ws, r, "SHAREHOLDER REGISTER AND ELECTIONS (SHARES)", 2, 7); r += 1
header_bar(ws, r, 2, 7)
for c, t in zip("BCDEFG", ["Holder group", "Shares held", "Share Alternative", "Cash Alternative", "% of disinterested", "Source"]):
    ws[f"{c}{r}"].value = t
r += 1
SH = {}
SH["con"] = r
put(ws, f"B{r}", "Offeror Concert Parties (Consortium)"); put(ws, f"C{r}", 1694177420, NUM0)
src(ws, f"G{r}", "SD p.87 table (39.89%)"); r += 1
cons_members = [("Starwood", 448933103, 600000000), ("SSW Entities", 213174600, 235000000), ("Sixth Street Entity", 0, 591666667),
                ("Warburg Pincus entities", 591440160, 520000000), ("Mr. Shen and Laurels", 258314831, 0),
                ("Redwood", 850000, 0), ("Mr. Gibson", 331427, 0), ("Qatar Holding", 127257914, 200000000)]
put(ws, f"B{r}", "  of which Rollover EquityCo Shares (sum of members below)")
SH["con_roll"] = r; r += 1
SH["mem0"] = r
for nm, rs, nmny in cons_members:
    put(ws, f"B{r}", "    " + nm); put(ws, f"D{r}", rs, NUM0)
    src(ws, f"G{r}", "SD p.76 (e)"); r += 1
SH["mem1"] = r - 1
put(ws, f"D{SH['con_roll']}", f"=SUM(D{SH['mem0']}:D{SH['mem1']})", NUM0)
put(ws, f"D{SH['con']}", f"=D{SH['con_roll']}", NUM0)
put(ws, f"E{SH['con']}", f"=C{SH['con']}-D{SH['con']}", NUM0)
src(ws, f"G{SH['con_roll']}", "Cash portion = Mr. Shen 53,875,385 (SD p.27)")
SH["iu"] = r
put(ws, f"B{r}", "IU Shareholders (irrevocable undertakings)"); put(ws, f"C{r}", 1349367713, NUM0); src(ws, f"G{r}", "SD p.87 (31.77%)"); r += 1
SH["iu0"] = r
for nm, sh, roll, s in [("OMERS", 456161943, 319313360, "SD p.87; rollover SD p.90"), ("Mr. Lim", 232262446, 0, "SD p.87; cash"),
                        ("Straits", 212797004, 0, "SD p.87; cash"), ("APG", 211057897, 0, "SD p.87; cash"),
                        ("SMBC", 205014113, 205014113, "SD p.87; rollover SD p.27"), ("Mr. Marsh", 32074310, 25324310, "SD p.87; rollover SD p.90")]:
    put(ws, f"B{r}", "    " + nm); put(ws, f"C{r}", sh, NUM0); put(ws, f"D{r}", roll, NUM0); put(ws, f"E{r}", f"=C{r}-D{r}", NUM0)
    put(ws, f"F{r}", f"=C{r}/$C${'{DIS}'}", PCT); src(ws, f"G{r}", s); r += 1
SH["iu1"] = r - 1
put(ws, f"D{SH['iu']}", f"=SUM(D{SH['iu0']}:D{SH['iu1']})", NUM0); put(ws, f"E{SH['iu']}", f"=C{SH['iu']}-D{SH['iu']}", NUM0)
SH["oth"] = r
put(ws, f"B{r}", "Other Disinterested Shareholders"); put(ws, f"C{r}", 1202645110, NUM0); src(ws, f"G{r}", "SD p.88 (28.32%)"); r += 1
SH["tru"] = r; put(ws, f"B{r}", "Trustee (Awards; does not vote)"); put(ws, f"C{r}", 352613, NUM0); src(ws, f"G{r}", "SD p.87, p.90 note 9"); r += 1
SH["kra"] = r; put(ws, f"B{r}", "Mr. Brett Harold Krause (INED)"); put(ws, f"C{r}", 145000, NUM0); src(ws, f"G{r}", "SD p.87"); r += 1
for rr in (SH["oth"], SH["tru"], SH["kra"]):
    put(ws, f"D{rr}", f"=ROUNDDOWN(C{rr}*{R('roll')},0)", NUM0); put(ws, f"E{rr}", f"=C{rr}-D{rr}", NUM0)
SH["dis"] = r
put(ws, f"B{r}", "Disinterested Shareholders, total", bold=True)
for c in "CDE":
    put(ws, f"{c}{r}", f"={c}{SH['iu']}+{c}{SH['oth']}+{c}{SH['tru']}+{c}{SH['kra']}", NUM0)
subtotal_style(ws, r, 2, 6); src(ws, f"G{r}", "SD p.88: 2,552,510,436 (60.11%)"); reg("dis_shares", ws, f"C{r}"); r += 1
SH["dis_rep"] = r; put(ws, f"B{r}", "Memo: Disinterested Shareholders per SD"); put(ws, f"C{r}", 2552510436, NUM0); src(ws, f"G{r}", "SD p.88, p.180"); r += 1
SH["tot"] = r
put(ws, f"B{r}", "Total Scheme Shares", bold=True)
for c in "CDE":
    put(ws, f"{c}{r}", f"={c}{SH['con']}+{c}{SH['dis']}", NUM0)
total_style(ws, r, 2, 6); r += 1
# fill % of disinterested
for rr in list(range(SH["iu0"], SH["iu1"] + 1)):
    ws[f"F{rr}"].value = f"=C{rr}/$C${SH['dis']}"
for rr in (SH["iu"], SH["oth"], SH["tru"], SH["kra"], SH["dis"]):
    put(ws, f"F{rr}", f"=C{rr}/$C${SH['dis']}", PCT)
reg("dis_pct_sum", ws, f"F{SH['dis']}")
reg("sh_tot", ws, f"C{SH['tot']}"); reg("sh_roll", ws, f"D{SH['tot']}"); reg("sh_cash", ws, f"E{SH['tot']}")
reg("sh_conroll", ws, f"D{SH['con']}"); reg("sh_iu", ws, f"C{SH['iu']}")
reg("sh_iuroll", ws, f"D{SH['iu']}"); reg("sh_elect", ws, f"D{SH['oth']}")
grid(ws, SH["con"], SH["tot"], 3, 6)
r += 1
section(ws, r, "OPTIONS AND AWARDS (SEE-THROUGH)", 2, 7); r += 1
header_bar(ws, r, 2, 7)
for c, t in zip("BCDEFG", ["Instrument", "Number", "Strike (HK$)", "See-through (HK$)", "Cash cost (HK$m)", "Source"]):
    ws[f"{c}{r}"].value = t
r += 1
OP0 = r
for nm, n, k in [("Tier 1 Options (US$0.46)", 7799856, 3.5880), ("KM Options (US$0.9445)", 4532315, 7.3671),
                 ("KM Options (US$1.1453)", 873103, 8.9333), ("KM Options (US$1.3655)", 948494, 10.6509),
                 ("KM Options (US$1.5172)", 1963729, 11.8342), ("Post-IPO Share Options", 384000, 22.78),
                 ("Post-IPO Share Options", 10118400, 24.50), ("Post-IPO Share Options", 6150000, 27.30)]:
    put(ws, f"B{r}", nm); put(ws, f"C{r}", n, NUM0); put(ws, f"D{r}", k, HKD4)
    put(ws, f"E{r}", f"=IF({R('price')}>D{r},{R('price')}-D{r},0.0001)", HKD4)
    put(ws, f"F{r}", f"=C{r}*E{r}/1000000", NUM)
    src(ws, f"G{r}", "Counts SD p.481; strikes JA p.20; nominal HK$0.0001 if out of the money (JA p.20)"); r += 1
OP1 = r - 1
put(ws, f"B{r}", "Awards (Award Proposal)"); put(ws, f"C{r}", "=" + R("awards"), NUM0); put(ws, f"E{r}", "=" + R("price"), HKD4)
put(ws, f"F{r}", f"=C{r}*E{r}/1000000", NUM); src(ws, f"G{r}", "SD p.86, p.9"); AW = r; r += 1
put(ws, f"B{r}", "Total options and awards cash", bold=True); put(ws, f"F{r}", f"=SUM(F{OP0}:F{AW})", NUM); subtotal_style(ws, r, 2, 6)
OPT = r; reg("opt_hk", ws, f"F{r}"); r += 1
put(ws, f"B{r}", "Memo: options count check vs SD p.86 total (32,769,897)"); put(ws, f"C{r}", f"=SUM(C{OP0}:C{OP1})", NUM0); OPCHK = r; r += 1
grid(ws, OP0, OPT, 3, 6)
r += 1
section(ws, r, "CASH REQUIREMENT AND FUNDING (SCALE-BACK PER SD p.77)", 2, 7); r += 1
F = {}
F["cash_sh_hk"] = r; put(ws, f"B{r}", "Cash Alternative consideration (HK$m)"); put(ws, f"C{r}", f"={R('sh_cash')}*{R('price')}/1000000", NUM); r += 1
F["opt_hk"] = r; put(ws, f"B{r}", "Option Offers and Award Proposal (HK$m)"); put(ws, f"C{r}", f"=F{OPT}", NUM); r += 1
F["need_hk"] = r; put(ws, f"B{r}", "Total cash required (HK$m)", bold=True); put(ws, f"C{r}", f"=C{F['cash_sh_hk']}+C{F['opt_hk']}", NUM); subtotal_style(ws, r, 2, 3); r += 1
F["need_hk_rep"] = r; put(ws, f"B{r}", "Memo: Offeror stated maximum cash (options assumed exercised)"); put(ws, f"C{r}", 27338.285975, NUM); src(ws, f"G{r}", "SD p.91: HK$27,338,285,975"); r += 1
F["need_us"] = r; put(ws, f"B{r}", "Total cash required (US$m)", bold=True); put(ws, f"C{r}", f"=C{F['need_hk']}/{R('fx_entry')}+{R('fees')}+{R('fac_fee')}", NUM); subtotal_style(ws, r, 2, 3)
src(ws, f"G{r}", "Includes fees (assumed 0)"); r += 1
F["nm_max"] = r; put(ws, f"B{r}", "New Money Subscription Consideration, maximum (US$m)"); r += 1
F["ss"] = r; put(ws, f"B{r}", "  of which Sixth Street Entity"); r += 1
F["ss_floor"] = r; put(ws, f"B{r}", "Sixth Street floor (US$m)"); put(ws, f"C{r}", 450, NUM); src(ws, f"G{r}", "SD p.77 (g)(ii)(B); 7.5% ownership floor ignored as non-binding in base"); r += 1
F["nm_min"] = r; put(ws, f"B{r}", "New money after full Sixth Street scale-back (US$m)"); put(ws, f"C{r}", f"=C{F['nm_max']}-(C{F['ss']}-C{F['ss_floor']})", NUM); r += 1
F["fac"] = r; put(ws, f"B{r}", "Offer Facility drawn (US$m)", bold=True)
put(ws, f"C{r}", f"=MIN({R('fac_cap')},MAX({R('fac_floor')},C{F['need_us']}-C{F['nm_max']}))", NUM); subtotal_style(ws, r, 2, 3)
src(ws, f"G{r}", "First reduce facility to no less than US$1.0bn (SD p.77)"); reg("fac", ws, f"C{r}"); r += 1
F["nm_req"] = r; put(ws, f"B{r}", "New money required (US$m)"); put(ws, f"C{r}", f"=C{F['need_us']}-C{F['fac']}", NUM); r += 1
F["nm"] = r; put(ws, f"B{r}", "New money funded (US$m)", bold=True); put(ws, f"C{r}", f"=MAX(C{F['nm_min']},C{F['nm_req']})", NUM)
subtotal_style(ws, r, 2, 3); reg("nm", ws, f"C{r}"); r += 1
F["excess"] = r; put(ws, f"B{r}", "Excess cash retained at Offeror (US$m)"); put(ws, f"C{r}", f"=C{F['nm']}-C{F['nm_req']}", NUM)
src(ws, f"G{r}", "Only if scale-back floor binds; SD App. V assumes nil (p.482)"); reg("excess", ws, f"C{r}"); r += 1
F["short"] = r; put(ws, f"B{r}", "Funding shortfall (US$m)"); put(ws, f"C{r}", f"=MAX(0,C{F['need_us']}-{R('fac_cap')}-C{F['nm_max']})", NUM); reg("short", ws, f"C{r}"); r += 1
F["fac_hk"] = r; put(ws, f"B{r}", "Memo: Offer Facility in HK$m (SD App. V item (b) HK$10,275.3m)"); put(ws, f"C{r}", f"=C{F['fac']}*{R('fx_entry')}", NUM); src(ws, f"G{r}", "SD p.481-483"); reg("fac_hk", ws, f"C{r}"); r += 1
# fill new money table
nm_rows = []
r += 1
header_bar(ws, r, 2, 7)
for c, t in zip("BCDEFG", ["New money commitments", "US$m (max)", "", "", "", "Source"]):
    ws[f"{c}{r}"].value = t
r += 1
NM0 = r
for nm, rs, nmny in cons_members:
    if nmny:
        put(ws, f"B{r}", nm); put(ws, f"C{r}", nmny / 1e6, NUM); src(ws, f"G{r}", "SD p.75 (d)")
        if nm.startswith("Sixth"):
            ss_row = r
        r += 1
NM1 = r - 1
put(ws, f"C{F['nm_max']}", f"=SUM(C{NM0}:C{NM1})", NUM); src(ws, f"G{F['nm_max']}", "SD p.75: US$2,146,666,667")
put(ws, f"C{F['ss']}", f"=C{ss_row}", NUM)
grid(ws, NM0, NM1, 3, 3)
r += 1
section(ws, r, "SOURCES AND USES (US$m)", 2, 7); r += 1
header_bar(ws, r, 2, 7)
for c, t in zip("BCDEFG", ["Uses", "US$m", "% total", "Sources", "US$m", "% total"]):
    ws[f"{c}{r}"].value = t
r += 1
U0 = r
roll_val = lambda shares_ref: f"={shares_ref}*{R('price')}/1000000/{R('fx_entry')}"
uses = [("Cash Alternative to Scheme Shareholders", f"=C{F['cash_sh_hk']}/{R('fx_entry')}"),
        ("Option Offers and Award Proposal (see-through)", f"=C{F['opt_hk']}/{R('fx_entry')}"),
        ("Share Alternative: rolled Scheme Shares (non-cash)", roll_val(R('sh_roll'))),
        ("Existing OpCo borrowings rolled", f"={R('gross_F')}*(1-{R('refi_pct')})"),
        ("Existing OpCo borrowings refinanced", f"={R('gross_F')}*{R('refi_pct')}"),
        ("Perpetual capital securities rolled", "=" + R("bs_perp_F")),
        ("Non-controlling interests rolled", "=" + R("bs_nci_F")),
        ("Transaction and financing fees", f"={R('fees')}+{R('fac_fee')}"),
        ("Cash retained at Offeror", f"=C{F['excess']}")]
sources = [("New money equity (Consortium)", f"=C{F['nm']}"),
           ("Offer Facility (certain funds, US$1.5bn cap)", f"=C{F['fac']}"),
           ("Rollover: Consortium members", roll_val(R('sh_conroll'))),
           ("Rollover: IU Shareholders (OMERS, SMBC, Mr. Marsh)", roll_val(R('sh_iuroll'))),
           ("Rollover: other elective holders", f"=({R('sh_roll')}-{R('sh_conroll')}-{R('sh_iuroll')})*{R('price')}/1000000/{R('fx_entry')}"),
           ("Existing OpCo borrowings rolled", f"={R('gross_F')}*(1-{R('refi_pct')})"),
           ("New OpCo debt (refinancing)", f"={R('gross_F')}*{R('refi_pct')}"),
           ("Perpetual capital securities rolled", "=" + R("bs_perp_F")),
           ("Non-controlling interests rolled", "=" + R("bs_nci_F"))]
n = max(len(uses), len(sources))
for i in range(n):
    if i < len(uses):
        put(ws, f"B{r+i}", uses[i][0]); put(ws, f"C{r+i}", uses[i][1], NUM)
    if i < len(sources):
        put(ws, f"E{r+i}", sources[i][0]); put(ws, f"F{r+i}", sources[i][1], NUM)
U1 = r + n - 1
r = U1 + 1
put(ws, f"B{r}", "Total uses", bold=True); put(ws, f"C{r}", f"=SUM(C{U0}:C{U1})", NUM)
put(ws, f"E{r}", "Total sources", bold=True); put(ws, f"F{r}", f"=SUM(F{U0}:F{U1})", NUM)
total_style(ws, r, 2, 7); UT = r
for i in range(n):
    if i < len(uses):
        put(ws, f"D{U0+i}", f"=C{U0+i}/C${UT}", PCT)
    if i < len(sources):
        put(ws, f"G{U0+i}", f"=F{U0+i}/F${UT}", PCT)
ws.column_dimensions["E"].width = 44
r += 1
put(ws, f"B{r}", "Check: Sources less Uses"); put(ws, f"C{r}", f"=ROUND(F{UT}-C{UT},6)", NUM); reg("su_chk", ws, f"C{r}"); r += 1
grid(ws, U0, UT, 3, 3); grid(ws, U0, UT, 6, 7)
SU_ROWS = (U0, U1, UT)
reg("su_total", ws, f"C{UT}")
r += 1
section(ws, r, "EQUITY VALUE, ENTERPRISE VALUE AND PRO FORMA CAPITALISATION", 2, 7); r += 1
P = {}
P["eqv_hk"] = r; put(ws, f"B{r}", "Equity value at Cancellation Price (HK$m)"); put(ws, f"C{r}", f"={R('price')}*{R('shares')}/1000000", NUM)
src(ws, f"G{r}", "SD App. V: HK$55,206.9m; anchor ~HK$55.2bn"); reg("eqv_hk", ws, f"C{r}"); r += 1
P["eqv"] = r; put(ws, f"B{r}", "Equity value (US$m)"); put(ws, f"C{r}", f"=C{P['eqv_hk']}/{R('fx_entry')}", NUM); src(ws, f"G{r}", "SD p.13: US$7,078m"); reg("eqv", ws, f"C{r}"); r += 1
P["see"] = r; put(ws, f"B{r}", "Fully diluted see-through value (HK$m)"); put(ws, f"C{r}", f"=C{P['eqv_hk']}+F{OPT}", NUM); src(ws, f"G{r}", "SD p.481: HK$55,488.7m"); r += 1
P["debt"] = r; put(ws, f"B{r}", "Add: borrowings incl. held-for-sale"); put(ws, f"C{r}", f"={R('gross_F')}+{R('hfs_debt')}", NUM); src(ws, f"G{r}", "SD p.13: US$6,279m"); r += 1
P["perp"] = r; put(ws, f"B{r}", "Add: perpetual securities"); put(ws, f"C{r}", "=" + R("bs_perp_F"), NUM); src(ws, f"G{r}", "SD p.13: US$743m"); r += 1
P["nci"] = r; put(ws, f"B{r}", "Add: non-controlling interests"); put(ws, f"C{r}", "=" + R("bs_nci_F"), NUM); src(ws, f"G{r}", "SD p.13: US$279m"); r += 1
P["cash"] = r; put(ws, f"B{r}", "Less: cash incl. held-for-sale"); put(ws, f"C{r}", f"=-({R('bs_cash_F')}+{R('hfs_cash')})", NUM); src(ws, f"G{r}", "SD p.13: US$(919)m"); r += 1
P["ev"] = r; put(ws, f"B{r}", "Enterprise value (US$m)", bold=True); put(ws, f"C{r}", f"=C{P['eqv']}+SUM(C{P['debt']}:C{P['cash']})", NUM)
total_style(ws, r, 2, 3); src(ws, f"G{r}", "SD p.13: US$13,460m"); reg("ev", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "EV / FY24 FM EBITDA"); put(ws, f"C{r}", f"=C{P['ev']}/{R('fmebitda_F')}", MULT); reg("ev_fm", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "EV / FY24 Adjusted EBITDA excl. IP fair value"); put(ws, f"C{r}", f"=C{P['ev']}/{R('adjxip_F')}", MULT); reg("ev_adj", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Price / FY24 NAV per share (ex-perpetuals)"); put(ws, f"C{r}", f"={R('price')}/({R('eqo_F')}*1000000/{R('shares_fy24')}*{R('fx_entry')})", MULT); r += 1
put(ws, f"B{r}", "Premium to undisturbed close (10 May 2024)"); put(ws, f"C{r}", f"={R('price')}/{R('p_undist')}-1", PCT); reg("prem_und", ws, f"C{r}"); src(ws, f"G{r}", "JA p.11: c.30.0%"); r += 1
put(ws, f"B{r}", "Premium to Last Trading Day close"); put(ws, f"C{r}", f"={R('price')}/{R('p_ltd')}-1", PCT); reg("prem_ltd", ws, f"C{r}"); src(ws, f"G{r}", "JA p.11: c.13.6%"); r += 1
put(ws, f"B{r}", "Premium to Pre-NBO close"); put(ws, f"C{r}", f"={R('price')}/{R('p_prenbo')}-1", PCT); reg("prem_nbo", ws, f"C{r}"); src(ws, f"G{r}", "JA p.11: c.55.7%"); r += 1
r += 1
header_bar(ws, r, 2, 7)
for c, t in zip("BCDEFG", ["Pro forma capitalisation at close", "US$m", "x FY24 FM EBITDA", "", "", ""]):
    ws[f"{c}{r}"].value = t
r += 1
PF0 = r
put(ws, f"B{r}", "OpCo borrowings (rolled + refinanced)"); put(ws, f"C{r}", "=" + R("gross_F"), NUM); r += 1
put(ws, f"B{r}", "Offer Facility (HoldCo)"); put(ws, f"C{r}", f"=C{F['fac']}", NUM); r += 1
put(ws, f"B{r}", "Total debt", bold=True); put(ws, f"C{r}", f"=C{PF0}+C{PF0+1}", NUM); subtotal_style(ws, r, 2, 4); PFD = r; r += 1
put(ws, f"B{r}", "Less: cash (OpCo + retained at Offeror)"); put(ws, f"C{r}", f"=-({R('bs_cash_F')}+C{F['excess']})", NUM); r += 1
put(ws, f"B{r}", "Pro forma net debt", bold=True); put(ws, f"C{r}", f"=C{PFD}+C{r-1}", NUM); subtotal_style(ws, r, 2, 4); PFN = r; reg("pf_nd", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Perpetual capital securities"); put(ws, f"C{r}", "=" + R("bs_perp_F"), NUM); r += 1
put(ws, f"B{r}", "Non-controlling interests"); put(ws, f"C{r}", "=" + R("bs_nci_F"), NUM); r += 1
put(ws, f"B{r}", "EquityCo equity (new money + rollover)"); put(ws, f"C{r}", f"=F{U0}+SUM(F{U0+2}:F{U0+4})", NUM); PFE = r; reg("eq_entry", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Pro forma capitalisation", bold=True); put(ws, f"C{r}", f"=SUM(C{PFN}:C{PFE})", NUM); total_style(ws, r, 2, 4); PFT = r; r += 1
for rr in range(PF0, PFT + 1):
    if ws[f"C{rr}"].value is not None:
        put(ws, f"D{rr}", f"=C{rr}/{R('fmebitda_F')}", MULT)
put(ws, f"B{r}", "Check: pro forma capitalisation less (EV + fees + retained cash), US$m")
put(ws, f"C{r}", f"=ROUND(C{PFT}-(C{P['ev']}+{R('hfs_cash')}-{R('hfs_debt')}+(F{OPT}-0)/{R('fx_entry')}+{R('fees')}+{R('fac_fee')}),3)", NUM)
src(ws, f"G{r}", "Ties PF capitalisation to SD EV bridge (adds option cash and fees; strips HFS items)")
reg("pf_chk", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "EquityCo shares in issue post-close"); put(ws, f"C{r}", f"={R('sh_roll')}+C{F['nm']}*1000000*{R('fx_entry')}/{R('price')}", NUM0)
src(ws, f"G{r}", "SD p.483: 3,477,953,818"); reg("eqco_sh", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Consortium share of EquityCo (new money + consortium rollover)"); put(ws, f"C{r}", f"=({R('sh_conroll')}+C{F['nm']}*1000000*{R('fx_entry')}/{R('price')})/C{r-1}", PCT)
reg("con_pct", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Memo: EquityCo value at entry (HK$m), SD App. V HK$45,213.4m"); put(ws, f"C{r}", f"=C{r-2}*{R('price')}/1000000", NUM); reg("eqco_hk", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Pro forma Net debt / FY24 FM EBITDA"); put(ws, f"C{r}", f"=C{PFN}/{R('fmebitda_F')}", MULT); reg("pf_lev", ws, f"C{r}"); r += 1
SU_PF = (PF0, PFT)
grid(ws, PF0, PFT, 3, 4)

# fix NAV ex-perp line now that eqo registered? (eqo_F not registered) -> register and rewrite
REG["eqo_F"] = ref(S3, f"F{B['eqo']}")

# ===========================================================================
# 06_Operating_Model
# ===========================================================================
ws = S6
setup(ws, {"A": 2, "B": 50, "C": 8, "D": 11, "E": 11, "F": 11, "G": 11, "H": 11, "I": 11, "J": 11, "K": 40}, freeze="D7")
title(ws, "06 | Operating Model FY25-FY30", "US$m. FY24A is actual. FY30 is projected to support the 2030 exit case. Live case per 02_Assumptions.")
YCOL = ["D", "E", "F", "G", "H", "I", "J"]
PCOL = YCOL[1:]
header_bar(ws, 5, 2, 11)
for c, t in zip(["B", "C"] + YCOL + ["K"], ["", "Unit", "FY24A", "FY25E", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "Note"]):
    ws[f"{c}5"].value = t
put(ws, "B6", "Fiscal year (31 Dec)")
for i, c in enumerate(YCOL):
    put(ws, f"{c}6", 2024 + i if i == 0 else f"={YCOL[i-1]}6+1", YR)
REG["yr_row"] = f"{q(ws)}!$D$6:$J$6"
O = {}
r = 8
section(ws, r, "FUND MANAGEMENT", 2, 11); r += 1


def orow(r, lab, unit, f24, ftmpl, fmt=NUM, style=None, note=""):
    put(ws, f"B{r}", lab, bold=style is not None); put(ws, f"C{r}", unit)
    if f24 is not None:
        put(ws, f"D{r}", f24, fmt)
    for i, c in enumerate(PCOL):
        p = YCOL[i]
        put(ws, f"{c}{r}", ftmpl.replace("{c}", c).replace("{p}", p), fmt)
    if style == "sub":
        subtotal_style(ws, r, 2, 10)
    if style == "tot":
        total_style(ws, r, 2, 10)
    if note:
        src(ws, f"K{r}", note)
    return r + 1


O["aum"] = r; r = orow(r, "Fee-related AUM, year end", "US$bn", "=" + R("aum_F"), f"={{p}}{r}*(1+{R('g_aum')})", note="RA p.3")
O["avg"] = r; r = orow(r, "Average Fee-related AUM", "US$bn", None, f"=AVERAGE({{p}}{O['aum']},{{c}}{O['aum']})")
O["bps"] = r; r = orow(r, "Management fee rate", "bps", "=" + R("h_bps"), f"={R('bps')}", fmt=BPS)
O["mfee"] = r; r = orow(r, "Management and transaction fees", "US$m", "=" + R("fmrev_F"), f"={{c}}{O['avg']}*{{c}}{O['bps']}/10000*1000")
O["prom"] = r; r = orow(r, "Promote fees", "US$m", 0, f"={{c}}{O['avg']}*{R('promote')}/10000*1000", note="FY24 nil (RA p.9)")
O["rev"] = r; r = orow(r, "Fund management revenue", "US$m", None, f"={{c}}{O['mfee']}+{{c}}{O['prom']}", style="sub")
put(ws, f"D{O['rev']}", f"=D{O['mfee']}+D{O['prom']}", NUM)
O["mar"] = r; r = orow(r, "FM EBITDA margin", "%", "=" + R("h_margin"), f"={R('margin')}", fmt=PCT)
O["fme"] = r; r = orow(r, "Fund Management EBITDA", "US$m", "=" + R("fmebitda_F"), f"={{c}}{O['rev']}*{{c}}{O['mar']}", style="sub", note="FY24A RA p.2")
r += 1
section(ws, r, "INVESTMENT AND DEVELOPMENT (BALANCE SHEET CAPITAL RECYCLING)", 2, 11); r += 1
O["bo"] = r; r = orow(r, "BS investments, opening", "US$m", None, f"={{p}}{r+5}")
O["co"] = r; r = orow(r, "Add: co-investment / development capex", "US$m", None, f"={{c}}{O['bo']}*{R('coinv')}")
O["dv"] = r; r = orow(r, "Less: divestments at book", "US$m", None, f"=-{{c}}{O['bo']}*{R('recyc')}")
O["rv"] = r; r = orow(r, "Revaluation (non-cash)", "US$m", None, f"={{c}}{O['bo']}*{R('reval')}")
r += 1
O["bc"] = r; r = orow(r, "BS investments, closing", "US$m", "=" + R("h_bsinv"), f"=SUM({{c}}{O['bo']}:{{c}}{O['rv']})", style="sub", note="FY24A: IP + JV + FVOCI + FVTPL + HFS net (03)")
# fix opening formula reference to previous closing
for i, c in enumerate(PCOL):
    ws[f"{c}{O['bo']}"].value = f"={YCOL[i]}{O['bc']}"
O["proc"] = r; r = orow(r, "Divestment proceeds (cash)", "US$m", None, f"=-{{c}}{O['dv']}*(1-{R('disc')})")
O["loss"] = r; r = orow(r, "Memo: loss on disposal vs book (non-cash)", "US$m", None, f"={{c}}{O['proc']}+{{c}}{O['dv']}")
O["inc"] = r; r = orow(r, "Cash income from BS investments", "US$m", None, f"={{c}}{O['bo']}*{R('yield')}", note="Distributions + dividends")
r += 1
section(ws, r, "GROUP CASH EBITDA AND PRE-FINANCING FREE CASH FLOW", 2, 11); r += 1
O["fme2"] = r; r = orow(r, "Fund Management EBITDA", "US$m", None, f"={{c}}{O['fme']}")
O["inc2"] = r; r = orow(r, "Cash income from BS investments", "US$m", None, f"={{c}}{O['inc']}")
O["corp"] = r; r = orow(r, "Unallocated corporate costs", "US$m", None, f"=-{R('corp')}", note="[ASSUMPTION] assumed 0")
O["ce"] = r; r = orow(r, "Group cash EBITDA", "US$m", None, f"=SUM({{c}}{O['fme2']}:{{c}}{O['corp']})", style="sub")
O["tax"] = r; r = orow(r, "Cash taxes", "US$m", None, f"=-{{c}}{O['fme']}*{R('tax')}")
O["cpx"] = r; r = orow(r, "PPE capex", "US$m", None, f"=-{{c}}{O['rev']}*{R('capex')}")
O["nwc"] = r; r = orow(r, "Change in net working capital", "US$m", None, f"=-({{c}}{O['rev']}-{{p}}{O['rev']})*{R('nwc')}")
O["coi"] = r; r = orow(r, "Co-investment / development capex", "US$m", None, f"=-{{c}}{O['co']}")
O["prc"] = r; r = orow(r, "Divestment proceeds", "US$m", None, f"={{c}}{O['proc']}")
O["ncd"] = r; r = orow(r, "Dividends to non-controlling interests", "US$m", None, f"=-{R('ncidiv')}")
O["fcf"] = r; r = orow(r, "Pre-financing free cash flow", "US$m", None, f"=SUM({{c}}{O['ce']}:{{c}}{O['ncd']})", style="tot")
grid(ws, 9, r - 1, 4, 10)
for k in ("fme", "fcf", "ce", "bc", "aum", "rev", "proc", "inc"):
    REG["op_" + k] = (ws, O[k])

# ===========================================================================
# 07_Debt_Cash_Sweep
# ===========================================================================
ws = S7
setup(ws, {"A": 2, "B": 50, "C": 8, "D": 11, "E": 11, "F": 11, "G": 11, "H": 11, "I": 11, "J": 11, "K": 44}, freeze="D7")
title(ws, "07 | Debt Schedule and Cash Sweep", "US$m. Interest on BEGINNING balances: no circularity, no iterative calculation required. D = pro forma at close (30 Jun 2025).")
header_bar(ws, 5, 2, 11)
for c, t in zip(["B", "C"] + YCOL + ["K"], ["", "Unit", "PF close", "FY25E", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "Note"]):
    ws[f"{c}5"].value = t
put(ws, "B6", "Fiscal year")
for i, c in enumerate(YCOL):
    put(ws, f"{c}6", f"={q(S6)}!{c}6", YR)
op = lambda k, c: f"{q(S6)}!{c}{O[k]}"
Dt = {}
r = 8
section(ws, r, "CASH AVAILABLE FOR DEBT SERVICE", 2, 11); r += 1


def drow(r, lab, unit, d, ftmpl, fmt=NUM, style=None, note=""):
    put(ws, f"B{r}", lab, bold=style is not None); put(ws, f"C{r}", unit)
    if d is not None:
        put(ws, f"D{r}", d, fmt)
    for i, c in enumerate(PCOL):
        p = YCOL[i]
        put(ws, f"{c}{r}", ftmpl.replace("{c}", c).replace("{p}", p), fmt)
    if style == "sub":
        subtotal_style(ws, r, 2, 10)
    if style == "tot":
        total_style(ws, r, 2, 10)
    if note:
        src(ws, f"K{r}", note)
    return r + 1


Dt["cb"] = r; r = drow(r, "Cash, beginning of year", "US$m", None, "={p}" + "{CE}")
Dt["fcf"] = r; r = drow(r, "Pre-financing free cash flow", "US$m", None, f"={q(S6)}!{{c}}{O['fcf']}")
Dt["i_op"] = r; r = drow(r, "Interest: OpCo rolled borrowings", "US$m", None, f"=-{{p}}{{OPR}}*{R('r_opco')}")
Dt["i_rf"] = r; r = drow(r, "Interest: OpCo refinanced tranche", "US$m", None, f"=-{{p}}{{OPF}}*{R('r_refi')}")
Dt["i_hc"] = r; r = drow(r, "Interest: Offer Facility / HoldCo term loan", "US$m", None, f"=-{{p}}{{HC}}*{R('r_fac')}*IF({{c}}$6=2025,{R('stub')},1)", note="FY25 stub: drawn 30 Jun 2025")
Dt["i_rcf"] = r; r = drow(r, "Interest: RCF", "US$m", None, f"=-{{p}}{{RCF}}*{R('r_rcf')}")
Dt["i_inc"] = r; r = drow(r, "Interest income on cash", "US$m", None, f"={{p}}{{CE}}*{R('r_cash')}")
Dt["perp"] = r; r = drow(r, "Perpetual securities distributions", "US$m", None, f"=-{R('bs_perp_F')}*{R('r_perp')}", note="Subordinated, deferrable (AR24 p.239)")
Dt["cads"] = r; r = drow(r, "Cash after interest and distributions", "US$m", None, f"=SUM({{c}}{Dt['cb']}:{{c}}{Dt['perp']})", style="sub")
Dt["mand"] = r; r = drow(r, "Mandatory amortisation: HoldCo term loan", "US$m", None, f"=-MIN({{p}}{{HC}},$D{{HC}}*{R('amort')})")
Dt["cam"] = r; r = drow(r, "Cash after mandatory debt service", "US$m", None, f"={{c}}{Dt['cads']}+{{c}}{Dt['mand']}", style="sub")
Dt["exc"] = r; r = drow(r, "Excess / (shortfall) vs minimum cash", "US$m", None, f"={{c}}{Dt['cam']}-{R('mincash')}")
r += 1
section(ws, r, "REVOLVER AND CASH SWEEP WATERFALL", 2, 11); r += 1
Dt["rdraw"] = r; r = drow(r, "RCF draw", "US$m", None, f"=MIN(MAX(0,-{{c}}{Dt['exc']}),{R('rcf_cap')}-{{p}}{{RCF}})")
Dt["rrep"] = r; r = drow(r, "RCF repayment", "US$m", None, f"=-MIN({{p}}{{RCF}},MAX(0,{{c}}{Dt['exc']}))")
Dt["sav"] = r; r = drow(r, "Cash available for sweep", "US$m", None, f"=MAX(0,{{c}}{Dt['exc']}+{{c}}{Dt['rrep']})*{R('sweep')}")
Dt["s_hc"] = r; r = drow(r, "Sweep: HoldCo term loan (first)", "US$m", None, f"=-MIN({{p}}{{HC}}+{{c}}{Dt['mand']},{{c}}{Dt['sav']})")
Dt["s_op"] = r; r = drow(r, "Sweep: OpCo borrowings (second)", "US$m", None, f"=-MIN({{p}}{{OPR}},{{c}}{Dt['sav']}+{{c}}{Dt['s_hc']})")
Dt["ce"] = r; r = drow(r, "Cash, end of year", "US$m", "TBD", f"={{c}}{Dt['cam']}+{{c}}{Dt['rdraw']}+{{c}}{Dt['rrep']}+{{c}}{Dt['s_hc']}+{{c}}{Dt['s_op']}", style="tot")
put(ws, f"D{Dt['ce']}", f"={R('bs_cash_F')}+{R('excess')}", NUM)
r += 1
section(ws, r, "DEBT BALANCES (END OF YEAR)", 2, 11); r += 1
Dt["opr"] = r; r = drow(r, "OpCo borrowings, rolled", "US$m", f"={R('gross_F')}*(1-{R('refi_pct')})", f"={{p}}{r}+{{c}}{Dt['s_op']}", note="RA p.18; maturities refinanced at OpCo")
Dt["opf"] = r; r = drow(r, "OpCo borrowings, refinanced tranche", "US$m", f"={R('gross_F')}*{R('refi_pct')}", f"={{p}}{r}")
Dt["hc"] = r; r = drow(r, "Offer Facility / HoldCo term loan", "US$m", f"={R('fac')}", f"={{p}}{r}+{{c}}{Dt['mand']}+{{c}}{Dt['s_hc']}", note="18-month bridge assumed termed out (analyst)")
Dt["rcf"] = r; r = drow(r, "RCF", "US$m", 0, f"={{p}}{r}+{{c}}{Dt['rdraw']}+{{c}}{Dt['rrep']}")
Dt["td"] = r; r = drow(r, "Total debt", "US$m", f"=SUM(D{Dt['opr']}:D{Dt['rcf']})", f"=SUM({{c}}{Dt['opr']}:{{c}}{Dt['rcf']})", style="sub")
Dt["nd"] = r; r = drow(r, "Net debt", "US$m", f"=D{Dt['td']}-D{Dt['ce']}", f"={{c}}{Dt['td']}-{{c}}{Dt['ce']}", style="tot")
Dt["min"] = r; r = drow(r, "Minimum of all debt balances (must be >= 0)", "US$m", f"=MIN(D{Dt['opr']}:D{Dt['rcf']})", f"=MIN({{c}}{Dt['opr']}:{{c}}{Dt['rcf']})")
r += 1
section(ws, r, "CREDIT STATISTICS AND COVENANT TESTS", 2, 11); r += 1
Dt["gint"] = r; r = drow(r, "Gross interest expense", "US$m", None, f"=-SUM({{c}}{Dt['i_op']}:{{c}}{Dt['i_rcf']})")
Dt["lev"] = r; r = drow(r, "Net debt / FM EBITDA", "x", f"=D{Dt['nd']}/{q(S6)}!D{O['fme']}", f"={{c}}{Dt['nd']}/{q(S6)}!{{c}}{O['fme']}", fmt=MULT)
Dt["lev2"] = r; r = drow(r, "Net debt / group cash EBITDA", "x", None, f"={{c}}{Dt['nd']}/{q(S6)}!{{c}}{O['ce']}", fmt=MULT)
Dt["icr"] = r; r = drow(r, "Interest cover (cash EBITDA / gross interest)", "x", None, f"={q(S6)}!{{c}}{O['ce']}/{{c}}{Dt['gint']}", fmt=MULT)
Dt["cl"] = r; r = drow(r, "Leverage test", "flag", None, f'=IF({{c}}{Dt["lev"]}<={R("cov_lev")},"PASS","BREACH")', fmt="@")
Dt["ci"] = r; r = drow(r, "ICR test", "flag", None, f'=IF({{c}}{Dt["icr"]}>={R("cov_icr")},"PASS","BREACH")', fmt="@")
Dt["liq"] = r; r = drow(r, "Liquidity test (year-end cash >= 0 after RCF)", "flag", None, f'=IF({{c}}{Dt["ce"]}>=0,"PASS","SHORTFALL")', fmt="@", note="SHORTFALL = unfunded gap; equity cure or asset sale needed")
grid(ws, 9, r - 1, 4, 10)
# substitute row tokens
tok = {"{CE}": str(Dt["ce"]), "{OPR}": str(Dt["opr"]), "{OPF}": str(Dt["opf"]), "{HC}": str(Dt["hc"]), "{RCF}": str(Dt["rcf"])}
for row in ws.iter_rows(min_row=9, max_row=r):
    for c in row:
        if isinstance(c.value, str):
            v = c.value
            for k, t in tok.items():
                v = v.replace(k, t)
            c.value = v
for i, c in enumerate(PCOL):
    ws[f"{c}{Dt['cb']}"].value = f"={YCOL[i]}{Dt['ce']}"
reg("debt_min_rng", ws, f"D{Dt['min']}")
REG["debt_min_range"] = f"{q(ws)}!$D${Dt['min']}:$J${Dt['min']}"

# ===========================================================================
# 08_Returns_Sensitivities
# ===========================================================================
ws = S8
setup(ws, {"A": 2, "B": 46, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 12, "J": 12, "K": 40}, freeze="C5")
title(ws, "08 | Returns and Sensitivities", "US$m unless stated. Grids are Excel Data Tables (What-If): they compute in Excel; driver cells E7:E12 must stay blank.")
r = 5
section(ws, r, "DATA-TABLE DRIVER CELLS (LEAVE BLANK)", 2, 11); r += 1
labels = {"price": ("Entry price override", "HK$/sh"), "mult": ("Exit multiple override", "x"), "roll": ("Rollover take-up override", "%"),
          "fx": ("HKD/USD override", "HK$/US$"), "year": ("Exit year override", "year"), "recyc": ("Asset recycling pace override", "%")}
for k, c in OV.items():
    rr = int(c[1:])
    put(ws, f"B{rr}", labels[k][0]); put(ws, f"C{rr}", labels[k][1])
    ws[c].fill = FILL_VER
    ws[c].font = Font(name=FONT, size=SZ, color=F_IN)
    ws[c].border = BOX
    src(ws, f"F{rr}", "Blank = use 02 / 05 inputs. Excel Data Tables write here during recalculation.")
r = 14
section(ws, r, "EXIT VALUATION", 2, 11); r += 1
X = {}
yr = R("year")


def idx(sheet, row):
    return f"INDEX({q(sheet)}!$D${row}:$J${row},MATCH({yr},{REG['yr_row']},0))"


X["fme"] = r; put(ws, f"B{r}", "Exit-year FM EBITDA"); put(ws, f"C{r}", "=" + idx(S6, O["fme"]), NUM); r += 1
X["mult"] = r; put(ws, f"B{r}", "Exit EV / FM EBITDA"); put(ws, f"C{r}", "=" + R("mult"), MULT); r += 1
X["fmev"] = r; put(ws, f"B{r}", "Fund management enterprise value"); put(ws, f"C{r}", f"=C{X['fme']}*C{X['mult']}", NUM); r += 1
X["bs"] = r; put(ws, f"B{r}", "BS investments at exit (book)"); put(ws, f"C{r}", "=" + idx(S6, O["bc"]), NUM); r += 1
X["bsv"] = r; put(ws, f"B{r}", "BS investments at exit, after haircut"); put(ws, f"C{r}", f"=C{X['bs']}*(1-{R('exit_hc')})", NUM); r += 1
X["ev"] = r; put(ws, f"B{r}", "Exit gross asset value", bold=True); put(ws, f"C{r}", f"=C{X['fmev']}+C{X['bsv']}", NUM); subtotal_style(ws, r, 2, 3); r += 1
X["debt"] = r; put(ws, f"B{r}", "Less: total debt at exit"); put(ws, f"C{r}", "=-" + idx(S7, Dt["td"]), NUM); r += 1
X["cash"] = r; put(ws, f"B{r}", "Add: cash at exit"); put(ws, f"C{r}", "=" + idx(S7, Dt["ce"]), NUM); r += 1
X["perp"] = r; put(ws, f"B{r}", "Less: perpetual securities"); put(ws, f"C{r}", "=-" + R("bs_perp_F"), NUM); r += 1
X["nci"] = r; put(ws, f"B{r}", "Less: non-controlling interests (book)"); put(ws, f"C{r}", "=-" + R("bs_nci_F"), NUM); r += 1
X["eq"] = r; put(ws, f"B{r}", "Exit equity value to EquityCo", bold=True); put(ws, f"C{r}", f"=MAX(0,SUM(C{X['ev']}:C{X['nci']}))", NUM); total_style(ws, r, 2, 3)
reg("exit_eq", ws, f"C{r}"); r += 1
X["ps"] = r; put(ws, f"B{r}", "Exit value per EquityCo Share (HK$)"); put(ws, f"C{r}", f"=C{X['eq']}*1000000*{R('fx')}/{R('eqco_sh')}", HKD); reg("exit_ps", ws, f"C{r}"); r += 1
X["ed"] = r; put(ws, f"B{r}", "Exit date"); put(ws, f"C{r}", f"=DATE({yr},12,31)", DATE); r += 1
X["en"] = r; put(ws, f"B{r}", "Entry date (Scheme Effective Date)"); put(ws, f"C{r}", "=" + R("d_eff"), DATE); r += 1
X["hold"] = r; put(ws, f"B{r}", "Holding period (years)"); put(ws, f"C{r}", f"=(C{X['ed']}-C{X['en']})/365.25", "0.00"); r += 1
r += 1
section(ws, r, "RETURNS BY HOLDER", 2, 11); r += 1
header_bar(ws, r, 2, 6)
for c, t in zip("BCDEF", ["", "Consortium (US$)", "Rollover holder (HK$/sh)", "Cash Alternative", "Rollover at 30% illiquidity"]):
    ws[f"{c}{r}"].value = t
    ws[f"{c}{r}"].alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
ws.row_dimensions[r].height = 40
r += 1
X["inv"] = r; put(ws, f"B{r}", "Invested at entry")
put(ws, f"C{r}", f"={R('nm')}+{R('sh_conroll')}*{R('price')}/1000000/{R('fx_entry')}", NUM)
put(ws, f"D{r}", "=" + R("price"), HKD); put(ws, f"E{r}", "=" + R("price"), HKD); put(ws, f"F{r}", "=" + R("p_eq_lo"), HKD)
src(ws, f"K{r}", "F: entry marked at SD App. V low end HK$9.10"); r += 1
X["pro"] = r; put(ws, f"B{r}", "Proceeds at exit")
put(ws, f"C{r}", f"={R('exit_eq')}*{R('con_pct')}", NUM); put(ws, f"D{r}", "=" + R("exit_ps"), HKD); put(ws, f"E{r}", "=" + R("price"), HKD); put(ws, f"F{r}", "=" + R("exit_ps"), HKD); r += 1
X["moic"] = r; put(ws, f"B{r}", "MOIC", bold=True)
for c in "CDEF":
    put(ws, f"{c}{r}", f"={c}{X['pro']}/{c}{X['inv']}", MOICF)
subtotal_style(ws, r, 2, 6); reg("moic_con", ws, f"C{r}"); reg("moic_roll", ws, f"D{r}"); r += 1
# XIRR blocks
X["cf_hdr"] = r; put(ws, f"B{r}", "XIRR cash flow dates"); put(ws, f"C{r}", f"=C{X['en']}", DATE); put(ws, f"D{r}", f"=C{X['ed']}", DATE); r += 1
X["cf_c"] = r; put(ws, f"B{r}", "Consortium cash flows (US$m)"); put(ws, f"C{r}", f"=-C{X['inv']}", NUM); put(ws, f"D{r}", f"=C{X['pro']}", NUM); r += 1
X["cf_r"] = r; put(ws, f"B{r}", "Rollover holder cash flows (HK$/sh)"); put(ws, f"C{r}", f"=-D{X['inv']}", HKD); put(ws, f"D{r}", f"=D{X['pro']}", HKD); r += 1
X["cf_i"] = r; put(ws, f"B{r}", "Rollover at illiquidity mark (HK$/sh)"); put(ws, f"C{r}", f"=-F{X['inv']}", HKD); put(ws, f"D{r}", f"=F{X['pro']}", HKD); r += 1
X["irr"] = r; put(ws, f"B{r}", "IRR (Excel XIRR)", bold=True)
put(ws, f"C{r}", f"=IF(C{X['pro']}<=0,-1,XIRR(C{X['cf_c']}:D{X['cf_c']},C{X['cf_hdr']}:D{X['cf_hdr']},0.05))", PCT)
put(ws, f"D{r}", f"=IF(D{X['pro']}<=0,-1,XIRR(C{X['cf_r']}:D{X['cf_r']},C{X['cf_hdr']}:D{X['cf_hdr']},0.05))", PCT)
put(ws, f"E{r}", 0, PCT); src(ws, f"E{r+1}", "Cash paid at close: no further return")
put(ws, f"F{r}", f"=IF(F{X['pro']}<=0,-1,XIRR(C{X['cf_i']}:D{X['cf_i']},C{X['cf_hdr']}:D{X['cf_hdr']},0.05))", PCT)
subtotal_style(ws, r, 2, 6); reg("irr_con", ws, f"C{r}"); reg("irr_roll", ws, f"D{r}"); r += 1
X["irr2"] = r; put(ws, f"B{r}", "Check: IRR from MOIC and holding period")
put(ws, f"C{r}", f"=IF(C{X['moic']}<=0,-1,C{X['moic']}^(1/C{X['hold']})-1)", PCT); reg("irr_chk", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "Breakeven exit multiple for 1.0x consortium MOIC")
put(ws, f"C{r}", f"=(C{X['inv']}/{R('con_pct')}-(C{X['bsv']}+SUM(C{X['debt']}:C{X['nci']})))/C{X['fme']}", MULT); reg("be_mult", ws, f"C{r}"); r += 1
grid(ws, X["inv"], X["irr2"], 3, 6)
r += 1
# ---------------- Sensitivity grids ----------------
GRIDS = {}


def dtable(r, name, ttl, row_label, col_label, out_ref, top_vals, top_fmt, side_vals, side_fmt, r1, r2):
    section(ws, r, ttl, 2, 11); r += 1
    put(ws, f"B{r}", f"Rows: {row_label}  |  Columns: {col_label}", italic=True, size=8, color=SLATE); r += 1
    corner = r
    put(ws, f"C{r}", "=" + out_ref, PCT)
    ws[f"C{r}"].font = Font(name=FONT, size=8, color="808080", italic=True)
    for j, v in enumerate(top_vals):
        cc = CL(4 + j)
        put(ws, f"{cc}{r}", v, top_fmt, bold=True)
        ws[f"{cc}{r}"].fill = FILL_SUB
    for i, v in enumerate(side_vals):
        put(ws, f"C{r+1+i}", v, side_fmt, bold=True)
        ws[f"C{r+1+i}"].fill = FILL_SUB
    last_col = CL(3 + len(top_vals))
    rng = f"D{r+1}:{last_col}{r+len(side_vals)}"
    if not os.environ.get("NO_DT"):
        ws[f"D{r+1}"] = DataTableFormula(ref=rng, dt2D=True, r1=r1, r2=r2)
    for i in range(len(side_vals)):
        for j in range(len(top_vals)):
            cell = ws.cell(r + 1 + i, 4 + j)
            cell.number_format = PCT
            cell.font = Font(name=FONT, size=SZ, color=F_CALC)
            cell.border = BOX
    GRIDS[name] = dict(corner=(r, 3), rows=len(side_vals), cols=len(top_vals), top=top_vals, side=side_vals, r1=r1, r2=r2)
    return r + len(side_vals) + 2


r = dtable(r, "g1", "CONSORTIUM IRR: ENTRY PRICE (HK$) vs EXIT EV / FM EBITDA", "Cancellation Price HK$11.50-14.50", "Exit multiple",
           R("irr_con").replace("'08_Returns_Sensitivities'!", ""), [13.0, 15.0, 17.0, 19.0, 21.0, 23.0, 25.0], MULT,
           [11.5, 12.0, 12.5, 13.0, 13.5, 14.0, 14.5], HKD, OV["mult"], OV["price"])
r = dtable(r, "g2", "ROLLOVER HOLDER IRR (HK$): SHARE ALTERNATIVE TAKE-UP vs HKD/USD AT EXIT", "Other disinterested take-up", "HKD per USD",
           R("irr_roll").replace("'08_Returns_Sensitivities'!", ""), [7.75, 7.78, 7.80, 7.85], HKD4,
           [0.0, 0.25, 0.5, 0.75, 1.0], PCT, OV["fx"], OV["roll"])
r = dtable(r, "g3", "CONSORTIUM IRR: EXIT YEAR vs ASSET RECYCLING PACE", "Exit year 2028-2030", "Recycling pace (% of opening BS investments p.a.)",
           R("irr_con").replace("'08_Returns_Sensitivities'!", ""), [0.0, 0.05, 0.10, 0.15, 0.20], PCT,
           [2028, 2029, 2030], YR, OV["recyc"], OV["year"])
G_END = r

# ===========================================================================
# 09_Rule210_Arbitrage
# ===========================================================================
ws = S9
setup(ws, {"A": 2, "B": 56, "C": 16, "D": 14, "E": 14, "F": 14, "G": 14, "H": 46}, freeze="C5")
title(ws, "09 | Rule 2.10 Voting Matrix and Merger-Arbitrage Spread", "Cayman Companies Act s.86 plus SFC Takeovers Code Rule 2.10. Shares unless stated.")
r = 5
section(ws, r, "LEGAL TESTS", 2, 8); r += 1
for t in ["Cayman s.86(2A): 75% in value of members present and voting (SD p.179). Headcount test removed 31 Aug 2022 [NOT IN FILINGS: Cayman Companies (Amendment) Act 2022].",
          "Rule 2.10(a): FOR >= 75% of votes attached to disinterested Scheme Shares cast at the Court Meeting (SD p.180).",
          "Rule 2.10(b): AGAINST <= 10% of votes attached to ALL disinterested Scheme Shares (SD p.180).",
          "Offeror Concert Parties abstain (CM p.5). Trustee shares count in the 10% denominator but are not voted (SD p.90 note 9)."]:
    put(ws, f"B{r}", t, size=8.5); r += 1
verify(ws, f"B{r-4}", "[NOT IN FILINGS: Cayman Companies (Amendment) Act 2022] SD p.179 quotes s.86(2A) value test only; abolition date of headcount test not stated in the filings.")
r += 1
section(ws, r, "INPUTS", 2, 8); r += 1
V = {}
for lab, val, key, s in [("Disinterested Scheme Shares at Court Meeting", 2553550703, "dis", "CM p.5 (4)"),
                         ("IU Shareholders (binding, vote FOR)", 1349367713, "iu", "SD p.87"),
                         ("Letters of Support (SK + MY.Alpha, non-binding)", "=60363892+43383700", "los", "SD p.86"),
                         ("Trustee shares (not voted)", 352613, "tru", "SD p.90 note 9; CM p.5")]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", val, NUM0); src(ws, f"H{r}", s); V[key] = r; r += 1
ws[f"C{V['los']}"].value = 60363892 + 43383700
ws[f"C{V['los']}"].font = Font(name=FONT, size=SZ, color=F_IN)
src(ws, f"H{V['los']}", "SD p.86: SK 60,363,892 + MY.Alpha 43,383,700")
put(ws, f"B{r}", "Include Letters of Support as FOR (1 = yes, 0 = no)"); put(ws, f"C{r}", 1, "0"); V["inc_los"] = r; src(ws, f"H{r}", "Interactive"); r += 1
put(ws, f"B{r}", "Turnout of remaining free float (% of shares)"); put(ws, f"C{r}", 0.40, PCT); V["turn"] = r; src(ws, f"H{r}", "Interactive. Actual: see results panel"); r += 1
put(ws, f"B{r}", "Of free float voting: % cast AGAINST"); put(ws, f"C{r}", 0.30, PCT); V["agst"] = r; src(ws, f"H{r}", "Interactive"); r += 1
put(ws, f"B{r}", "Reference share price for blocking stake (HK$)"); put(ws, f"C{r}", "=" + R("p_ltd"), HKD); V["px"] = r; src(ws, f"H{r}", "Last Trading Day close (JA p.11)"); r += 1
r += 1
section(ws, r, "INTERACTIVE VOTING MATRIX", 2, 8); r += 1
put(ws, f"B{r}", "Free float (disinterested ex-IU, ex-LoS if included, ex-Trustee)"); put(ws, f"C{r}", f"=C{V['dis']}-C{V['iu']}-C{V['los']}*C{V['inc_los']}-C{V['tru']}", NUM0); V["ff"] = r; r += 1
put(ws, f"B{r}", "Votes FOR"); put(ws, f"C{r}", f"=C{V['iu']}+C{V['los']}*C{V['inc_los']}+C{V['ff']}*C{V['turn']}*(1-C{V['agst']})", NUM0); V["for"] = r; r += 1
put(ws, f"B{r}", "Votes AGAINST"); put(ws, f"C{r}", f"=C{V['ff']}*C{V['turn']}*C{V['agst']}", NUM0); V["ag"] = r; r += 1
put(ws, f"B{r}", "Votes cast"); put(ws, f"C{r}", f"=C{V['for']}+C{V['ag']}", NUM0); subtotal_style(ws, r, 2, 3); V["cast"] = r; r += 1
put(ws, f"B{r}", "s.86 / Rule 2.10(a): FOR as % of votes cast"); put(ws, f"C{r}", f"=C{V['for']}/C{V['cast']}", PCT2); V["fp"] = r
put(ws, f"D{r}", f'=IF(C{r}>=0.75,"PASS","FAIL")', "@"); r += 1
put(ws, f"B{r}", "Rule 2.10(b): AGAINST as % of all disinterested shares"); put(ws, f"C{r}", f"=C{V['ag']}/C{V['dis']}", PCT2); V["ap"] = r
put(ws, f"D{r}", f'=IF(C{r}<=0.1,"PASS","FAIL")', "@"); r += 1
put(ws, f"B{r}", "Scheme outcome", bold=True); put(ws, f"D{r}", f'=IF(AND(D{V["fp"]}="PASS",D{V["ap"]}="PASS"),"APPROVED","BLOCKED")', "@"); subtotal_style(ws, r, 2, 4); r += 1
r += 1
section(ws, r, "BLOCKING STAKE ANALYSIS", 2, 8); r += 1
put(ws, f"B{r}", "Rule 2.10(b) blocking stake: shares voted AGAINST (10% + 1 share)"); put(ws, f"C{r}", f"=ROUNDDOWN(C{V['dis']}*0.1,0)+1", NUM0); V["blk"] = r; r += 1
put(ws, f"B{r}", "  as % of total issued shares"); put(ws, f"C{r}", f"=C{V['blk']}/{R('shares_cm')}", PCT2); r += 1
put(ws, f"B{r}", "  cost at reference price (HK$m)"); put(ws, f"C{r}", f"=C{V['blk']}*C{V['px']}/1000000", NUM); V["blk_hk"] = r; reg("blk_hk", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "  cost at reference price (US$m)"); put(ws, f"C{r}", f"=C{V['blk_hk']}/{R('fx')}", NUM); r += 1
put(ws, f"B{r}", "s.86 / 2.10(a) blocking stake if only IU (+LoS) vote FOR"); put(ws, f"C{r}", f"=ROUNDDOWN((C{V['iu']}+C{V['los']}*C{V['inc_los']})/3,0)+1", NUM0); V["blk2"] = r; r += 1
put(ws, f"B{r}", "Binding constraint for a blocker (lower share count)"); put(ws, f"C{r}", f'=IF(C{V["blk"]}<C{V["blk2"]},"Rule 2.10(b) 10% test","75% value test")', "@"); r += 1
put(ws, f"B{r}", "Memo: SD-stated 10% threshold at LPD (2,552,510,436 basis)"); put(ws, f"C{r}", 255251044, NUM0); src(ws, f"H{r}", "SD p.180"); r += 1
reg("blk", ws, f"C{V['blk']}")
r += 1
section(ws, r, "ACTUAL COURT MEETING RESULT, 13 JUNE 2025", 2, 8); r += 1
put(ws, f"B{r}", "Votes FOR"); put(ws, f"C{r}", 2037420087, NUM0); src(ws, f"H{r}", "CM p.4"); A1 = r; r += 1
put(ws, f"B{r}", "Votes AGAINST"); put(ws, f"C{r}", 556572, NUM0); src(ws, f"H{r}", "CM p.4"); A2 = r; r += 1
put(ws, f"B{r}", "FOR % of votes cast"); put(ws, f"C{r}", f"=C{A1}/(C{A1}+C{A2})", PCT2); put(ws, f"D{r}", f'=IF(C{r}>=0.75,"PASS","FAIL")', "@"); src(ws, f"H{r}", "CM p.4: 99.97%"); reg("act_for", ws, f"C{r}"); r += 1
put(ws, f"B{r}", "AGAINST % of all disinterested shares"); put(ws, f"C{r}", f"=C{A2}/C{V['dis']}", PCT2); put(ws, f"D{r}", f'=IF(C{r}<=0.1,"PASS","FAIL")', "@"); src(ws, f"H{r}", "CM p.4: 0.02%"); r += 1
put(ws, f"B{r}", "Turnout (votes cast / disinterested shares)"); put(ws, f"C{r}", f"=(C{A1}+C{A2})/C{V['dis']}", PCT2); r += 1
r += 1
section(ws, r, "MERGER-ARBITRAGE SPREAD TO HK$13.00 (PAYMENT BY 10 JULY 2025)", 2, 8); r += 1
put(ws, f"B{r}", "Annual cost of carry (financing)"); put(ws, f"C{r}", 0.045, PCT2); verify(ws, f"C{r}", "[ASSUMPTION] My estimate for HIBOR-based funding cost; not in filings."); src(ws, f"H{r}", "My assumption"); V["coc"] = r; r += 1
put(ws, f"B{r}", "Round-trip dealing costs (bps of price)"); put(ws, f"C{r}", 15, BPS); verify(ws, f"C{r}", "[ASSUMPTION] My estimate (stamp duty, levies, commission)."); src(ws, f"H{r}", "My assumption"); V["tc"] = r; r += 1
put(ws, f"B{r}", "Break price assumption (HK$, undisturbed close)"); put(ws, f"C{r}", "=" + R("p_undist"), HKD); V["brk"] = r; r += 1
header_bar(ws, r, 2, 8)
for c, t in zip("BCDEFGH", ["Pricing date", "Close (HK$)", "Gross spread", "Days to pay", "Annualised gross", "Annualised net", "Implied completion probability"]):
    ws[f"{c}{r}"].value = t
r += 1
ARB0 = r
for d, p in [(dt.date(2024, 11, 28), 11.44), (dt.date(2024, 12, 31), 11.94), (dt.date(2025, 1, 28), 11.98), (dt.date(2025, 2, 28), 12.16),
             (dt.date(2025, 3, 31), 12.24), (dt.date(2025, 4, 30), 12.36), (dt.date(2025, 5, 19), 12.80)]:
    put(ws, f"B{r}", d, DATE); put(ws, f"C{r}", p, HKD)
    put(ws, f"D{r}", f"={R('price')}/C{r}-1", PCT2)
    put(ws, f"E{r}", f"={R('d_pay')}-B{r}", NUM0)
    put(ws, f"F{r}", f"=(1+D{r})^(365/E{r})-1", PCT)
    put(ws, f"G{r}", f"=(1+D{r}-C${V['coc']}*E{r}/365-C${V['tc']}/10000)^(365/E{r})-1", PCT)
    put(ws, f"H{r}", f"=(C{r}-C${V['brk']})/({R('price')}-C${V['brk']})", PCT)
    r += 1
ARB1 = r - 1
src(ws, f"B{r}", "Prices: SD p.450 (App. IV month-end closes; 28 Nov 2024 = Last Trading Day; 19 May 2025 = LPD). Pay date EF p.3.")
reg("arb_last", ws, f"F{ARB1}")
grid(ws, ARB0, ARB1, 2, 8)

# ===========================================================================
# 10_Checks
# ===========================================================================
ws = S10
setup(ws, {"A": 2, "B": 64, "C": 16, "D": 10, "E": 50}, freeze="C5")
title(ws, "10 | Model Integrity Checks", "OK = passes. ERR = investigate before use.")
header_bar(ws, 4, 2, 5)
for c, t in zip("BCDE", ["Check", "Value", "Status", "Logic"]):
    ws[f"{c}4"].value = t
r = 5
CHK0 = r
checks = [
    ("Balance sheet balances FY22", "=" + R("bschk_D"), "=ABS(C{r})<0.01", "Assets - liabilities - equity = 0"),
    ("Balance sheet balances FY23", "=" + R("bschk_E"), "=ABS(C{r})<0.01", ""),
    ("Balance sheet balances FY24", "=" + R("bschk_F"), "=ABS(C{r})<0.01", ""),
    ("Cash flow tie-out FY22 (closing cash)", "=" + R("cfchk_D"), "=ABS(C{r})<0.01", "Computed vs reported closing cash"),
    ("Cash flow tie-out FY23", "=" + R("cfchk_E"), "=ABS(C{r})<0.01", ""),
    ("Cash flow tie-out FY24", "=" + R("cfchk_F"), "=ABS(C{r})<0.01", ""),
    ("CFO tie-out FY24", "=" + R("cfochk_F"), "=ABS(C{r})<0.01", ""),
    ("Sources less Uses = 0", "=" + R("su_chk"), "=ABS(C{r})<0.001", "05_Sources_Uses"),
    ("Projected debt balances >= 0 (minimum across all years)", f"=MIN({REG['debt_min_range']})", "=C{r}>=-0.001", "07_Debt_Cash_Sweep"),
    ("Disinterested holder split sums to 100%", "=" + R("dis_pct_sum"), "=ABS(C{r}-1)<0.000001", "05 register"),
    ("Concert + Disinterested = shares in issue (SD p.86)", f"={R('sh_tot')}-{R('shares')}", "=C{r}=0", "05 register"),
    ("Disinterested total = SD p.88 figure", f"={q(S5)}!C{SH['dis']}-{q(S5)}!C{SH['dis_rep']}", "=C{r}=0", ""),
    ("Options count = SD p.86 (32,769,897)", f"={q(S5)}!C{OPCHK}-32769897", "=C{r}=0", ""),
    ("Offer Facility draw = SD App. V HK$10,275,289,415 (base, 0% elective rollover)", f"=IF({R('roll')}=0,{R('fac_hk')}-10275.289415,0)", "=ABS(C{r})<0.01", "SD p.483"),
    ("EquityCo shares = SD p.483 (3,477,953,818) at base", f"=IF({R('roll')}=0,{R('eqco_sh')}-3477953818,0)", "=ABS(C{r})<1", ""),
    ("Enterprise value = SD p.13 US$13,460m (+/- 1)", f"={R('ev')}-13460", "=ABS(C{r})<1", ""),
    ("Pro forma capitalisation ties to EV bridge", "=" + R("pf_chk"), "=ABS(C{r})<0.01", ""),
    ("No funding shortfall vs facility cap + new money", "=" + R("short"), "=C{r}<=0", ""),
    ("IRR (XIRR) consistent with MOIC-based IRR", f"={R('irr_con')}-{R('irr_chk')}", "=ABS(C{r})<0.005", "Two dates only: XIRR and CAGR should agree"),
    ("Data-table driver cells blank", f'=COUNTA({q(S8)}!$E$7:$E$12)', "=C{r}=0", "Must be blank outside Data Table recalcs"),
]
for lab, val, test, logic in checks:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", val, '#,##0.000;(#,##0.000);"-"')
    put(ws, f"D{r}", f'=IF({test.replace("{r}", str(r))[1:]},"OK","ERR")', "@", align="center")
    src(ws, f"E{r}", logic); r += 1
CHK1 = r - 1
put(ws, f"B{r}", "OVERALL MODEL STATUS", bold=True)
put(ws, f"D{r}", f'=IF(COUNTIF(D{CHK0}:D{CHK1},"ERR")=0,"OK","ERR")', "@", bold=True, align="center")
total_style(ws, r, 2, 5); reg("chk_all", ws, f"D{r}")
grid(ws, CHK0, CHK1, 3, 4)

# ===========================================================================
# 01_Cover
# ===========================================================================
ws = S1
setup(ws, {"A": 2, "B": 44, "C": 18, "D": 18, "E": 4, "F": 34, "G": 18}, freeze=None)
ws["B2"].value = "ESR GROUP LIMITED (HKEX: 1821)"
ws["B2"].font = Font(name=FONT, size=14, bold=True, color=NAVY)
ws["B3"].value = "Take-private by Starwood, SSW Partners, Sixth Street, Warburg Pincus and QIA via Cayman s.86 scheme | Leveraged buyout model"
ws["B3"].font = Font(name=FONT, size=9, italic=True, color=SLATE)
ws["B4"].value = "Model date 21 Dec 2026. All figures from HKEXnews filings unless flagged. Scheme effective 30 Jun 2025; delisted 3 Jul 2025."
ws["B4"].font = Font(name=FONT, size=8, color=SLATE)
r = 6
section(ws, r, "DEAL TOMBSTONE", 2, 4); r += 1
put(ws, f"B{r}", "Unit toggle (1 = US$m, 2 = HK$m)"); put(ws, f"C{r}", 1, "0"); reg("unit", ws, f"C{r}")
dv5 = DataValidation(type="whole", operator="between", formula1="1", formula2="2"); ws.add_data_validation(dv5); dv5.add(f"C{r}")
put(ws, f"D{r}", f'=IF(C{r}=2,"HK$m","US$m")', "@"); r += 1
mul = f"IF({R('unit')}=2,{R('fx')},1)"
TS0 = r
for lab, f, fmt in [
    ("Offeror", '="MEGA BidCo (EquityCo: MEGA EquityCo)"', "@"),
    ("Cancellation Price, Cash Alternative (HK$/share)", "=" + R("price"), HKD),
    ("Share Alternative", '="1 EquityCo Share per Scheme Share"', "@"),
    ("Equity value at offer", f"={R('eqv')}*{mul}", NUM),
    ("Enterprise value (SD bridge)", f"={R('ev')}*{mul}", NUM),
    ("EV / FY24 FM EBITDA", "=" + R("ev_fm"), MULT),
    ("EV / FY24 Adj. EBITDA excl. IP fair value", "=" + R("ev_adj"), MULT),
    ("Premium to undisturbed close (HK$10.00, 10 May 2024)", "=" + R("prem_und"), PCT),
    ("Premium to Last Trading Day (HK$11.44)", "=" + R("prem_ltd"), PCT),
    ("New money equity", f"={R('nm')}*{mul}", NUM),
    ("Offer Facility drawn (cap US$1.5bn)", f"={R('fac')}*{mul}", NUM),
    ("Rollover equity (Share Alternative)", f"={R('sh_roll')}*{R('price')}/1000000/{R('fx_entry')}*{mul}", NUM),
    ("Pro forma net debt / FY24 FM EBITDA", "=" + R("pf_lev"), MULT),
    ("Consortium MOIC (live case)", "=" + R("moic_con"), MOICF),
    ("Consortium IRR (XIRR, live case)", "=" + R("irr_con"), PCT),
    ("Court Meeting: FOR % of disinterested votes cast", "=" + R("act_for"), PCT2),
    ("Model integrity (10_Checks)", "=" + R("chk_all"), "@"),
]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", f, fmt, align="right"); r += 1
grid(ws, TS0, r - 1, 3, 3)
r += 1
section(ws, r, "TIMELINE", 2, 4); r += 1
for lab, k in [("Rule 3.7 announcement", "d_r37"), ("Rule 3.5 Joint Announcement", "d_ja"), ("Scheme Document", "d_sd"),
               ("Court Meeting and EGM", "d_cm"), ("Scheme effective", "d_eff"), ("Listing withdrawn", "d_delist")]:
    put(ws, f"B{r}", lab); put(ws, f"C{r}", "=" + R(k), DATE, align="right"); r += 1
# TOC and legend on the right
r2 = 6
header_bar(ws, r2, 6, 7, "CONTENTS"); r2 += 1
for sh, d in [(S1, "Tombstone, toggles, legend"), (S2, "Case switch, drivers, debt terms, fees"), (S3, "FY22-FY24 IS, BS, CF, EBITDA bridge"),
              (S4, "Comps and sum-of-the-parts"), (S5, "Elections, S&U, pro forma cap"), (S6, "FY25-FY30 segment projections"),
              (S7, "Debt, sweep, covenants"), (S8, "Exit, MOIC, XIRR, data tables"), (S9, "Voting matrix, blocking stake, arb spread"),
              (S10, "OK / ERR audit flags")]:
    c = put(ws, f"F{r2}", sh.title, color="0000FF")
    c.hyperlink = f"#'{sh.title}'!A1"
    c.font = Font(name=FONT, size=SZ, color=NAVY, underline="single")
    src(ws, f"G{r2}", d); r2 += 1
r2 += 1
header_bar(ws, r2, 6, 7, "COLOUR LEGEND"); r2 += 1
for lab, col, fill in [("Hard-coded input (sourced or analyst)", F_IN, None), ("Formula, same sheet", F_CALC, None), ("Link from another sheet", F_LINK, None),
                       ("Not in filings: my assumption", F_IN, FILL_VER), ("Subtotal", F_CALC, FILL_SUB)]:
    c = put(ws, f"F{r2}", lab, color=col)
    if fill:
        c.fill = fill
    put(ws, f"G{r2}", 1234.5 if col != F_CALC else "=1234.5", NUM, color=col)
    if fill:
        ws[f"G{r2}"].fill = fill
    r2 += 1
r2 += 1
header_bar(ws, r2, 6, 7, "SOURCE KEY (PDF PAGE NUMBERS)"); r2 += 1
for k, v in [("JA", "Joint Announcement, 4 Dec 2024"), ("SD", "Scheme Document, 22 May 2025"), ("RA", "FY2024 results announcement, 25 Mar 2025"),
             ("AR24 / AR23", "Annual Reports 2024 / 2023"), ("R37", "Rule 3.7 announcement, 13 May 2024"), ("CM", "Court Meeting results, 13 Jun 2025"),
             ("EF", "Effective date announcement, 2 Jul 2025")]:
    put(ws, f"F{r2}", k, bold=True); src(ws, f"G{r2}", v); r2 += 1
ws.page_setup.orientation = "landscape"

# Workbook calc settings
wb.calculation = CalcProperties(fullCalcOnLoad=True, calcMode="auto")
wb.active = 0
wb.properties.creator = wb.properties.lastModifiedBy = "Sanchit Kamat"
wb.properties.title = "ESR Group (1821): take-private LBO model"
wb.save(OUT)

import json
meta = {"GRIDS": GRIDS, "OV": OV, "SU_ROWS": SU_ROWS, "SU_PF": SU_PF, "SOTP_ROWS": SOTP_ROWS,
        "O": O, "Dt": Dt, "X": X, "SO": SO, "ARB": [ARB0, ARB1], "REG": {k: v for k, v in REG.items() if isinstance(v, str)}}
json.dump(meta, open(OUT.replace(".xlsx", "_meta.json"), "w"), indent=1, default=str)
print("saved", OUT)
