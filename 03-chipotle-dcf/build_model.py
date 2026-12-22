"""Build Chipotle (CMG) 3-statement + DCF model as an Excel workbook.
All historicals come from SEC EDGAR (10-K FY2025, 10-K FY2024, 10-Q Q3 2026).
Every model cell is a formula; hardcodes live only on Source_Data and as blue inputs on Drivers / WACC / DCF.
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter

OUT = sys.argv[1]

BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
SANS, SERIF = "Arial", "Times New Roman"
F_MM = '#,##0.0_);(#,##0.0);"–"_)'
F_INT = '#,##0_);(#,##0);"–"_)'
F_K = '#,##0_);(#,##0);"–"_)'
F_PCT = '0.0%_);(0.0%);"–"_)'
F_PCT2 = '0.00%_);(0.00%);"–"_)'
F_PS = '$#,##0.00_);($#,##0.00);"–"_)'
F_X = '0.0"x"'
F_DAYS = '0.0'
F_DOL = '$#,##0.00'
thin = Side(style="thin", color="000000")
hair = Side(style="hair", color="808080")

URL_10K25 = "https://www.sec.gov/Archives/edgar/data/1058090/000105809026000009/cmg-20251231.htm"
URL_10K24 = "https://www.sec.gov/Archives/edgar/data/1058090/000105809025000014/cmg-20241231.htm"
URL_10Q = "https://www.sec.gov/Archives/edgar/data/1058090/000105809026000104/cmg-20260930.htm"
URL_XBRL = "https://data.sec.gov/api/xbrl/companyfacts/CIK0001058090.json"
URL_PX = "https://en.cryptonomist.ch/2026/12/19/cmg-chipotle-stock-analysis-3573-close/"
URL_RF = "https://www.advisorperspectives.com/dshort/updates/2026/12/18/treasury-yields-snapshot-december-18-2026"
URL_BETA = "https://stockanalysis.com/stocks/cmg/statistics/"
URL_ERP = "https://pages.stern.nyu.edu/~adamodar/New_Home_Page/datafile/histimpl.html"

YEARS = list(range(2023, 2036))          # 2023A..2035E
HIST = [2023, 2024, 2025]
PROJ = [y for y in YEARS if y > 2025]
FIRST_COL = 3                            # column C
COL = {y: get_column_letter(FIRST_COL + i) for i, y in enumerate(YEARS)}
PREV = {y: COL.get(y - 1) for y in YEARS}
LASTC = COL[2035]

wb = Workbook()
wb.remove(wb.active)


def font(color=BLACK, bold=False, italic=False, name=SANS, size=10, underline=None):
    return Font(name=name, size=size, color=color, bold=bold, italic=italic, underline=underline)


def setup(ws, title, subtitle, widths=None):
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].font = font(name=SERIF, size=16, bold=True)
    ws["A2"] = subtitle
    ws["A2"].font = font(name=SERIF, size=11, italic=True)
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 12
    for y in YEARS:
        ws.column_dimensions[COL[y]].width = 11
    if widths:
        for k, v in widths.items():
            ws.column_dimensions[k].width = v


def year_header(ws, row, unit_label="($ in millions)"):
    ws.cell(row=row, column=1, value=unit_label).font = font(italic=True)
    ws.cell(row=row, column=2, value="Unit").font = font(bold=True)
    for y in YEARS:
        c = ws[f"{COL[y]}{row}"]
        c.value = f"{y}{'A' if y in HIST else 'E'}"
        c.font = font(name=SERIF, bold=True, size=11)
        c.alignment = Alignment(horizontal="right")
        c.border = Border(bottom=thin)
    ws.cell(row=row, column=1).border = Border(bottom=thin)
    ws.cell(row=row, column=2).border = Border(bottom=thin)
    # Actual / projected banner
    ws[f"{COL[2023]}{row-1}"] = "Historical (10-K)"
    ws[f"{COL[2026]}{row-1}"] = "Projected"
    for k in (COL[2023], COL[2026]):
        ws[f"{k}{row-1}"].font = font(italic=True, size=9)


def color_for(v):
    if isinstance(v, str) and v.startswith("="):
        return GREEN if "!" in v else BLACK
    return BLUE


def put(ws, addr, v, fmt=None, bold=False, comment=None, color=None):
    c = ws[addr]
    c.value = v
    c.font = font(color=color or color_for(v), bold=bold)
    if fmt:
        c.number_format = fmt
    if comment:
        c.comment = Comment(comment, "Model")
    return c


# ---------------------------------------------------------------------------
# Row registry so formulas can reference rows on any sheet (incl. forward refs)
# ---------------------------------------------------------------------------
R = {}


def layout(sheet, start, items):
    """items: list of (key|None, ...). Assign row numbers sequentially."""
    R.setdefault(sheet, {})
    r = start
    for it in items:
        if it[0]:
            R[sheet][it[0]] = r
        r += 1
    return items


def ref(sheet, key, col, here=None, absolute=False):
    row = R[sheet][key]
    a = f"${col}${row}" if absolute else f"{col}{row}"
    return a if sheet == here else f"'{sheet}'!{a}"


# ===========================================================================
# 1. Source_Data — raw values as filed ($ thousands), the only place historicals are typed
# ===========================================================================
SD = "Source_Data"
SRC_COLS = {2023: "C", 2024: "D", 2025: "E", "Q3": "F"}
src_items = [
    ("h_is", "INCOME STATEMENT ($ thousands)", None, None, None),
    ("rev", "Total revenue", "Revenues", [9871649, 11313853, 11925601], URL_10K25),
    ("food", "Food, beverage and packaging", "CostDirectMaterial", [2912564, 3374516, 3526992], URL_10K25),
    ("labor", "Labor", "CostDirectLabor", [2440982, 2789789, 2991680], URL_10K25),
    ("occ", "Occupancy", "OccupancyNet", [503264, 563374, 624898], URL_10K25),
    ("otherop", "Other operating costs", "OtherCostAndExpenseOperating", [1428747, 1568482, 1755824], URL_10K25),
    ("ga", "General and administrative expenses", "GeneralAndAdministrativeExpense", [633584, 697483, 652017], URL_10K25),
    ("da", "Depreciation and amortization", "DepreciationDepletionAndAmortization", [319394, 335030, 361382], URL_10K25),
    ("preopen", "Pre-opening costs", "PreOpeningCosts", [36931, 41897, 49507], URL_10K25),
    ("impair", "Impairment, closure costs and asset disposals", "GainLossOnSalesOfAssetsAndAssetImpairmentCharges (sign flipped)", [38370, 26949, 27503], URL_10K25),
    ("opinc", "Income from operations (as reported)", "OperatingIncomeLoss", [1557813, 1916333, 1935798], URL_10K25),
    ("intinc", "Interest and other income, net", "OtherNonoperatingIncomeExpense", [62693, 93897, 73721], URL_10K25),
    ("tax", "Provision for income taxes", "IncomeTaxExpenseBenefit", [391769, 476120, 473758], URL_10K25),
    ("ni", "Net income (as reported)", "NetIncomeLoss", [1228737, 1534110, 1535761], URL_10K25),
    ("dilsh", "Diluted weighted-average shares (thousands)", "WeightedAverageNumberOfDilutedSharesOutstanding", [1385500, 1376555, 1342616], URL_10K25),
    (None,),
    ("h_bs", "BALANCE SHEET ($ thousands, at Dec 31)", None, None, None),
    ("cash", "Cash, cash equivalents and restricted cash", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents", [586163, 778379, 385909], URL_10K25),
    ("invcur", "Investments, current", "MarketableSecuritiesCurrent", [734838, 674378, 698591, 268354], URL_10K25),
    ("invlt", "Long-term investments", "LongTermInvestments", [564488, 868025, 197123, 100365], URL_10K25),
    ("ar", "Accounts receivable, net", "AccountsReceivableNetCurrent", [115535, 143963, 156466], URL_10K25),
    ("inv", "Inventory", "InventoryNet", [39309, 48942, 49508], URL_10K25),
    ("prepaid", "Prepaid expenses and other current assets", "PrepaidExpenseAndOtherAssetsCurrent", [117462, 97538, 120450], URL_10K25),
    ("taxrec", "Income tax receivable", "IncomeTaxesReceivable", [52960, 67229, 91393], URL_10K25),
    ("ppe", "Leasehold improvements, property and equipment, net", "PropertyPlantAndEquipmentNet", [2170038, 2390126, 2679361], URL_10K25),
    ("rou", "Operating lease assets", "OperatingLeaseRightOfUseAsset", [3578548, 4000127, 4463010], URL_10K25),
    ("gw", "Goodwill", "Goodwill", [21939, 21939, 21939], URL_10K25),
    ("othera", "Other assets", "OtherAssetsNoncurrent", [63082, 113728, 130781], URL_10K25),
    ("totassets", "Total assets (as reported)", "Assets", [8044362, 9204374, 8994531], URL_10K25),
    ("ap", "Accounts payable", "AccountsPayableCurrent", [197646, 210695, 212813], URL_10K25),
    ("payroll", "Accrued payroll and benefits", "EmployeeRelatedLiabilitiesCurrent", [227537, 261913, 250126], URL_10K25),
    ("accrued", "Accrued liabilities", "AccruedLiabilitiesCurrent", [147688, 179747, 182448], URL_10K25),
    ("unearned", "Unearned revenue", "ContractWithCustomerLiabilityCurrent", [209680, 238577, 240375], URL_10K25),
    ("leasecur", "Current operating lease liabilities", "OperatingLeaseLiabilityCurrent", [248074, 277836, 302380], URL_10K25),
    ("leasenc", "Long-term operating lease liabilities", "OperatingLeaseLiabilityNoncurrent", [3803551, 4262782, 4773434], URL_10K25),
    ("dtl", "Deferred income tax liabilities", "DeferredIncomeTaxLiabilitiesNet", [89109, 46208, 125674], URL_10K25),
    ("otherl", "Other long-term liabilities", "OtherLiabilitiesNoncurrent", [58870, 71070, 76674], URL_10K25),
    ("totliab", "Total liabilities (as reported)", "Liabilities", [4982155, 5548828, 6163924], URL_10K25),
    ("common", "Common stock", "CommonStockValue", [18741, 13586, 13044], URL_10K25),
    ("apic", "Additional paid-in capital", "AdditionalPaidInCapitalCommonStock", [1937794, 2078010, 2204944], URL_10K25),
    ("treas", "Treasury stock, at cost", "TreasuryStockCommonValue (negative)", [-4944656, 0, 0], URL_10K24),
    ("aoci", "Accumulated other comprehensive loss", "AccumulatedOtherComprehensiveIncomeLossNetOfTax", [-6657, -10282, -7289], URL_10K25),
    ("re", "Retained earnings", "RetainedEarningsAccumulatedDeficit", [6056985, 1574232, 619908], URL_10K25),
    ("equity", "Total shareholders' equity (as reported)", "StockholdersEquity", [3062207, 3655546, 2830607], URL_10K25),
    (None,),
    ("h_cf", "CASH FLOW STATEMENT ($ thousands)", None, None, None),
    ("cf_deftax", "Deferred income tax provision", "DeferredIncomeTaxExpenseBenefit", [-9505, -42937, 79483], URL_10K25),
    ("cf_impair", "Impairment, closure costs and asset disposals", "10-K cash flow statement", [37025, 24582, 26576], URL_10K25),
    ("cf_credit", "Provision for credit losses", "ProvisionForDoubtfulAccounts", [1570, 215, -657], URL_10K25),
    ("cf_sbc", "Stock-based compensation expense", "ShareBasedCompensation", [124016, 131730, 119543], URL_10K25),
    ("cf_other", "Other non-cash items", "OtherNoncashIncomeExpense (negative)", [-13080, -3472, -14661], URL_10K25),
    ("cf_ar", "Change in accounts receivable", "IncreaseDecreaseInAccountsReceivable (neg.)", [-11216, -29274, -11383], URL_10K25),
    ("cf_inv", "Change in inventory", "IncreaseDecreaseInInventories (neg.)", [-3649, -9797, -710], URL_10K25),
    ("cf_prepaid", "Change in prepaid expenses and other current assets", "10-K cash flow statement", [-39211, 9244, -33042], URL_10K25),
    ("cf_rou", "Operating lease assets (non-cash amortization)", "10-K cash flow statement", [254241, 285587, 332685], URL_10K25),
    ("cf_othera", "Change in other assets", "10-K cash flow statement", [4204, -17690, -5155], URL_10K25),
    ("cf_ap", "Change in accounts payable", "IncreaseDecreaseInAccountsPayable", [5313, 8467, -7449], URL_10K25),
    ("cf_payroll", "Change in accrued payroll and benefits", "IncreaseDecreaseInEmployeeRelatedLiabilities", [57048, 34857, -12113], URL_10K25),
    ("cf_accrued", "Change in accrued liabilities", "IncreaseDecreaseInAccruedLiabilities", [3188, 27284, -10499], URL_10K25),
    ("cf_unearned", "Change in unearned revenue", "IncreaseDecreaseInContractWithCustomerLiability", [35685, 46139, 40710], URL_10K25),
    ("cf_tax", "Change in income tax payable/receivable", "IncreaseDecreaseInIncomeTaxesPayableNetOfIncomeTaxesReceivable", [-5237, -14363, -24125], URL_10K25),
    ("cf_leasel", "Operating lease liabilities (cash payments)", "IncreaseDecreaseInOperatingLeaseLiability", [-214477, -217894, -258228], URL_10K25),
    ("cf_otherl", "Change in other long-term liabilities", "IncreaseDecreaseInOtherOperatingLiabilities", [9431, 3258, -4192], URL_10K25),
    ("cfo", "Net cash provided by operating activities (as reported)", "NetCashProvidedByUsedInOperatingActivities", [1783477, 2105076, 2113926], URL_10K25),
    ("capex", "Purchases of leasehold improvements, property and equipment", "PaymentsToAcquirePropertyPlantAndEquipment (neg.)", [-560731, -593603, -666336, -640597], URL_10K25),
    ("cf_invbuy", "Purchases of investments", "PaymentsToAcquireMarketableSecurities (neg.)", [-1115131, -986673, -28222], URL_10K25),
    ("cf_invmat", "Maturities of investments", "ProceedsFromSaleAndMaturityOfMarketableSecurities", [729853, 722637, 659476], URL_10K25),
    ("cf_eqsale", "Proceeds from sale of equipment", "ProceedsFromSaleOfMachineryAndEquipment", [0, 20113, 0], URL_10K25),
    ("buyback", "Repurchase of common stock", "PaymentsForRepurchaseOfCommonStock (neg.)", [-592349, -1001559, -2425516, -1464934], URL_10K25),
    ("cf_withh", "Tax withholding on stock-based compensation", "PaymentsRelatedToTaxWithholdingForShareBasedCompensation (neg.)", [-69146, -74229, -49458], URL_10K25),
    ("cf_finoth", "Other financing activities", "ProceedsFromPaymentsForOtherFinancingActivities", [843, 2089, 4076], URL_10K25),
    ("cf_fx", "Effect of exchange rates on cash", "EffectOfExchangeRate...", [381, -1635, -416], URL_10K25),
    ("cash_beg", "Cash, cash equivalents and restricted cash, beginning of year", "10-K cash flow statement", [408966, 586163, 778379], URL_10K25),
    (None,),
    ("h_ops", "OPERATING DATA (company-owned restaurants, count)", None, None, None),
    ("units_end", "Restaurants at end of period", "10-K MD&A, Restaurant Activity table", [3437, 3726, 4042, 4267], URL_10K25),
    ("openings", "Restaurant openings", "10-K MD&A, Restaurant Activity table", [None, 304, 334, 233], URL_10K25),
    ("closures", "Permanent closures and relocations", "10-K MD&A, Restaurant Activity table", [None, -15, -18, -8], URL_10K25),
    (None,),
    ("h_q3", "LATEST 10-Q (quarter ended Sep 30, 2026) AND MARKET DATA", None, None, None),
    ("rev9m", "Total revenue, nine months ended Sep 30, 2026 ($ thousands)", "Revenues", [None, None, None, 9729966], URL_10Q),
    ("opinc9m", "Income from operations, nine months 2026 ($ thousands)", "OperatingIncomeLoss", [None, None, None, 1374622], URL_10Q),
    ("basicsh", "Common shares outstanding at Oct 26, 2026 (thousands)", "dei:EntityCommonStockSharesOutstanding", [None, None, None, 1264975], URL_10Q),
    ("dilinc", "Dilutive stock awards, Q3 2026 (thousands)", "IncrementalCommonSharesAttributableToShareBasedPaymentArrangements", [None, None, None, 2276], URL_10Q),
    ("price", "Share price, close Dec 18, 2026 ($ per share)", "Market data", [None, None, None, 35.73], URL_PX),
    ("rf", "10-year US Treasury yield, Dec 18, 2026", "Market data", [None, None, None, 0.0498], URL_RF),
    ("beta", "Equity beta (CMG)", "stockanalysis.com statistics", [None, None, None, 0.92], URL_BETA),
    ("erp", "Implied equity risk premium (Damodaran, start of 2026)", "Damodaran histimpl", [None, None, None, 0.0423], URL_ERP),
]
layout(SD, 6, src_items)

ws = wb.create_sheet(SD)
setup(ws, "Source Data: Chipotle Mexican Grill, Inc. (NYSE: CMG)",
      "Every historical number in the model is typed once here, exactly as filed with the SEC. All other sheets link to this page.",
      widths={"A": 58, "B": 46, "C": 13, "D": 13, "E": 13, "F": 13, "G": 70})
hdr = 5
for k, t in (("A", "Line item"), ("B", "XBRL tag / location in filing"), ("C", "FY2023"), ("D", "FY2024"),
             ("E", "FY2025"), ("F", "Q3 2026 / latest"), ("G", "Source document")):
    c = ws[f"{k}{hdr}"]
    c.value = t
    c.font = font(name=SERIF, bold=True, size=11)
    c.border = Border(bottom=thin)
    if k in "CDEF":
        c.alignment = Alignment(horizontal="right")
for it in src_items:
    if not it[0]:
        continue
    r = R[SD][it[0]]
    key, label, tag, vals, url = it
    if vals is None:
        ws[f"A{r}"] = label
        ws[f"A{r}"].font = font(name=SERIF, bold=True, size=11)
        continue
    ws[f"A{r}"] = label
    ws[f"A{r}"].font = font()
    ws[f"B{r}"] = tag
    ws[f"B{r}"].font = font(size=8, italic=True, color="595959")
    for i, v in enumerate(vals):
        if v is None:
            continue
        col = "CDEF"[i]
        fmt = F_K
        if key in ("price",):
            fmt = F_DOL
        elif key in ("rf", "erp"):
            fmt = F_PCT2
        elif key == "beta":
            fmt = "0.00"
        put(ws, f"{col}{r}", v, fmt)
    ws[f"G{r}"] = url
    ws[f"G{r}"].font = font(size=8, color="595959")
# check rows
r0 = max(R[SD].values()) + 2
ws[f"A{r0}"] = "TIE-OUT CHECKS (should all be zero)"
ws[f"A{r0}"].font = font(name=SERIF, bold=True, size=11)
checks = [
    ("Revenue less all expenses less reported operating income",
     lambda c: f"={c}{R[SD]['rev']}-SUM({c}{R[SD]['food']}:{c}{R[SD]['impair']})-{c}{R[SD]['opinc']}"),
    ("Operating income + other income - tax less reported net income",
     lambda c: f"={c}{R[SD]['opinc']}+{c}{R[SD]['intinc']}-{c}{R[SD]['tax']}-{c}{R[SD]['ni']}"),
    ("Assets less liabilities less equity",
     lambda c: f"={c}{R[SD]['totassets']}-{c}{R[SD]['totliab']}-{c}{R[SD]['equity']}"),
    ("Sum of equity accounts less reported equity",
     lambda c: f"=SUM({c}{R[SD]['common']}:{c}{R[SD]['re']})-{c}{R[SD]['equity']}"),
]
for i, (lab, fn) in enumerate(checks):
    rr = r0 + 1 + i
    ws[f"A{rr}"] = lab
    ws[f"A{rr}"].font = font(italic=True)
    for c in "CDE":
        put(ws, f"{c}{rr}", fn(c), F_K)
R[SD]["_chk_first"] = r0 + 1
R[SD]["_chk_last"] = r0 + len(checks)
ws.freeze_panes = "C6"


def sd(key, y):
    """Link to Source_Data in $ millions."""
    return f"'{SD}'!{SRC_COLS[y]}{R[SD][key]}"


# ===========================================================================
# Sheet layouts (row numbers first, formulas after)
# ===========================================================================
DR, IS, BS, CF, WC, DCF = "Drivers", "Income_Statement", "Balance_Sheet", "Cash_Flow", "WACC", "DCF"

dr_items = layout(DR, 6, [
    ("h_units", "REVENUE BUILD: RESTAURANTS x SALES PER RESTAURANT"),
    ("units_beg", "Restaurants, beginning of year"),
    ("openings", "(+) New restaurant openings"),
    ("closures", "(–) Closures and relocations"),
    ("units_end", "Restaurants, end of year"),
    ("unit_g", "   Growth in restaurant count"),
    ("units_avg", "Average restaurants open during year"),
    ("rpu", "Revenue per average restaurant ($mm)"),
    ("rpu_g", "   Growth in revenue per restaurant"),
    ("revenue", "Total revenue ($mm)"),
    (None, ""),
    ("h_cost", "OPERATING COSTS (% OF REVENUE)"),
    ("p_food", "Food, beverage and packaging"),
    ("p_labor", "Labor"),
    ("p_occ", "Occupancy (includes rent on leased restaurants)"),
    ("p_otherop", "Other operating costs"),
    ("p_ga", "General and administrative"),
    ("p_preopen", "Pre-opening costs"),
    ("p_impair", "Impairment, closure costs and asset disposals"),
    ("p_da", "Depreciation as % of beginning net PP&E"),
    ("p_tax", "Effective tax rate"),
    ("p_sbc", "Stock-based compensation (% of revenue)"),
    ("p_yield", "Interest yield on beginning cash + investments"),
    (None, ""),
    ("h_capex", "CAPITAL SPENDING"),
    ("capex_unit", "Capex per new restaurant ($mm)"),
    ("p_maint", "Maintenance, remodel and technology capex (% of revenue)"),
    ("capex", "Total capital expenditures ($mm)"),
    ("p_capex", "   Capex as % of revenue"),
    (None, ""),
    ("h_nwc", "WORKING CAPITAL"),
    ("d_ar", "Accounts receivable (days of revenue)"),
    ("d_inv", "Inventory (days of food cost)"),
    ("p_prepaid", "Prepaid and other current assets (% of revenue)"),
    ("d_ap", "Accounts payable (days of food cost)"),
    ("p_payroll", "Accrued payroll (% of revenue)"),
    ("p_accrued", "Accrued liabilities (% of revenue)"),
    ("p_unearned", "Unearned revenue / gift cards (% of revenue)"),
    (None, ""),
    ("h_cap", "CASH AND CAPITAL RETURN"),
    ("invest", "Investments balance held ($mm)"),
    ("mincash", "Minimum cash balance ($mm)"),
    ("bb_price", "Average buyback price ($ per share)"),
])

is_items = layout(IS, 6, [
    ("revenue", "Total revenue"),
    ("rev_g", "   Growth"),
    (None, ""),
    ("food", "Food, beverage and packaging"),
    ("labor", "Labor"),
    ("occ", "Occupancy"),
    ("otherop", "Other operating costs"),
    ("rest_costs", "Total restaurant operating costs"),
    ("rlm", "   Restaurant-level margin"),
    ("ga", "General and administrative"),
    ("da", "Depreciation and amortization"),
    ("preopen", "Pre-opening costs"),
    ("impair", "Impairment, closure costs and asset disposals"),
    ("totexp", "Total operating expenses"),
    (None, ""),
    ("ebit", "Income from operations (EBIT)"),
    ("ebit_m", "   EBIT margin"),
    ("intinc", "Interest and other income, net"),
    ("pretax", "Income before income taxes"),
    ("tax", "Provision for income taxes"),
    ("tax_r", "   Effective tax rate"),
    ("ni", "Net income"),
    ("ni_m", "   Net margin"),
    (None, ""),
    ("ebitda", "EBITDA (EBIT + D&A)"),
    ("ebitda_m", "   EBITDA margin"),
    ("dilsh", "Diluted shares (mm)"),
    ("eps", "Diluted EPS ($)"),
])

bs_items = layout(BS, 6, [
    ("h_a", "ASSETS"),
    ("cash", "Cash, cash equivalents and restricted cash"),
    ("invest", "Investments (current + long-term)"),
    ("ar", "Accounts receivable, net"),
    ("inv", "Inventory"),
    ("prepaid", "Prepaid expenses and other current assets"),
    ("taxrec", "Income tax receivable"),
    ("ppe", "Leasehold improvements, property and equipment, net"),
    ("rou", "Operating lease assets"),
    ("gw", "Goodwill"),
    ("othera", "Other assets"),
    ("tota", "Total assets"),
    (None, ""),
    ("h_l", "LIABILITIES"),
    ("ap", "Accounts payable"),
    ("payroll", "Accrued payroll and benefits"),
    ("accrued", "Accrued liabilities"),
    ("unearned", "Unearned revenue"),
    ("leasecur", "Current operating lease liabilities"),
    ("leasenc", "Long-term operating lease liabilities"),
    ("dtl", "Deferred income tax liabilities"),
    ("otherl", "Other long-term liabilities"),
    ("totl", "Total liabilities"),
    (None, ""),
    ("h_e", "SHAREHOLDERS' EQUITY"),
    ("apic", "Common stock and additional paid-in capital"),
    ("treas", "Treasury stock"),
    ("aoci", "Accumulated other comprehensive loss"),
    ("re", "Retained earnings"),
    ("tote", "Total shareholders' equity"),
    ("totle", "Total liabilities and shareholders' equity"),
    (None, ""),
    ("check", "Balance check: assets – liabilities – equity (must be 0)"),
])

cf_items = layout(CF, 6, [
    ("h_o", "OPERATING ACTIVITIES"),
    ("ni", "Net income"),
    ("da", "Depreciation and amortization"),
    ("sbc", "Stock-based compensation"),
    ("deftax", "Deferred income taxes"),
    ("impair", "Impairment, closure costs and asset disposals"),
    ("othnc", "Other non-cash items"),
    ("ar", "(Increase) / decrease in accounts receivable"),
    ("inv", "(Increase) / decrease in inventory"),
    ("prepaid", "(Increase) / decrease in prepaid and other current assets"),
    ("taxrec", "Change in income tax payable / receivable"),
    ("othera", "(Increase) / decrease in other assets"),
    ("ap", "Increase / (decrease) in accounts payable"),
    ("payroll", "Increase / (decrease) in accrued payroll"),
    ("accrued", "Increase / (decrease) in accrued liabilities"),
    ("unearned", "Increase / (decrease) in unearned revenue"),
    ("lease", "Operating leases, net (expense above cash rent)"),
    ("otherl", "Increase / (decrease) in other long-term liabilities"),
    ("cfo", "Cash from operating activities"),
    (None, ""),
    ("h_i", "INVESTING ACTIVITIES"),
    ("capex", "Capital expenditures"),
    ("netinv", "Net (purchases) / maturities of investments"),
    ("othi", "Other investing"),
    ("cfi", "Cash from investing activities"),
    (None, ""),
    ("h_f", "FINANCING ACTIVITIES"),
    ("buyback", "Share repurchases"),
    ("othf", "Tax withholding on equity awards and other"),
    ("cff", "Cash from financing activities"),
    (None, ""),
    ("fx", "Effect of exchange rates"),
    ("netchg", "Net change in cash"),
    ("beg", "Cash, beginning of year"),
    ("end", "Cash, end of year"),
    (None, ""),
    ("fcf", "Memo: free cash flow (CFO – capex)"),
    ("chk_cfo", "Check: CFO vs. 10-K reported (must be 0)"),
    ("chk_cash", "Check: ending cash vs. balance sheet (must be 0)"),
])

wacc_items = layout(WC, 5, [
    ("h_mkt", "MARKET VALUE OF THE COMPANY"),
    ("price", "Share price (close, Dec 18, 2026)"),
    ("basicsh", "Basic shares outstanding (mm, Oct 26, 2026)"),
    ("dilinc", "Dilutive stock awards (mm)"),
    ("dilsh", "Diluted shares outstanding (mm)"),
    ("mcap", "Market value of equity ($mm)"),
    ("debt", "Total debt ($mm)"),
    ("dv", "Debt + equity ($mm)"),
    (None, ""),
    ("h_ke", "COST OF EQUITY (CAPM)"),
    ("rf", "Risk-free rate (10-year Treasury)"),
    ("beta", "Equity beta"),
    ("erp", "Equity risk premium"),
    ("ke", "Cost of equity = Rf + beta x ERP"),
    (None, ""),
    ("h_kd", "COST OF DEBT"),
    ("kd", "Pre-tax cost of debt"),
    ("t", "Tax rate"),
    ("kd_at", "After-tax cost of debt"),
    (None, ""),
    ("h_w", "WEIGHTED AVERAGE COST OF CAPITAL"),
    ("we", "Equity weight E / (D + E)"),
    ("wd", "Debt weight D / (D + E)"),
    ("wacc", "WACC"),
])

# ---------------------------------------------------------------------------
# Projection inputs (blue). Index 0 = 2026E ... 9 = 2035E
# ---------------------------------------------------------------------------
INP = {
    "openings": [340, 355, 365, 370, 370, 360, 340, 310, 280, 250],
    "closures": [-10] * 10,
    "rpu_g": [0.005, 0.020, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025, 0.025],
    "p_food": [0.296, 0.295, 0.294, 0.293, 0.292, 0.292, 0.292, 0.292, 0.292, 0.292],
    "p_labor": [0.256, 0.254, 0.252, 0.250, 0.249, 0.248, 0.248, 0.248, 0.248, 0.248],
    "p_occ": [0.054, 0.053, 0.052, 0.052, 0.051, 0.051, 0.051, 0.051, 0.051, 0.051],
    "p_otherop": [0.155, 0.153, 0.151, 0.150, 0.149, 0.148, 0.148, 0.148, 0.148, 0.148],
    "p_ga": [0.056, 0.055, 0.054, 0.053, 0.052, 0.051, 0.050, 0.050, 0.050, 0.050],
    "p_preopen": [0.004, 0.004, 0.004, 0.004, 0.0035, 0.0035, 0.003, 0.003, 0.0025, 0.0025],
    "p_impair": [0.003, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025, 0.0025],
    "p_da": [0.15] * 10,
    "p_tax": [0.25] * 10,
    "p_sbc": [0.009] * 10,
    "p_yield": [0.030] * 10,
    "capex_unit": [1.60, 1.62, 1.65, 1.68, 1.71, 1.74, 1.77, 1.80, 1.83, 1.86],
    "p_maint": [0.022, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020, 0.020],
    "d_ar": [4.8] * 10,
    "d_inv": [5.1] * 10,
    "p_prepaid": [0.010] * 10,
    "d_ap": [22.0] * 10,
    "p_payroll": [0.021] * 10,
    "p_accrued": [0.015] * 10,
    "p_unearned": [0.020] * 10,
    "mincash": [400] * 10,
}
INP_NOTE = {
    "openings": "2026E: management guided 350-370 openings incl. 10-15 partner-operated (10-K FY2025, MD&A); 233 company-owned opened in 9M 2026 (10-Q). Later years taper toward long-term unit target.",
    "closures": "About 15-18 closures/relocations a year in 2024-2025 (10-K Restaurant Activity table).",
    "rpu_g": "2026E: 9M 2026 average restaurant sales -0.8% vs. comps +1.6% (10-Q). Long run: ~2.5% menu price + traffic.",
    "p_food": "FY2025 29.6%; 9M 2026 29.6% (10-Q).",
    "p_labor": "FY2025 25.1%; 9M 2026 25.6% (10-Q).",
    "p_occ": "FY2025 5.2%; 9M 2026 5.4% (10-Q).",
    "p_otherop": "FY2025 14.7%; 9M 2026 15.5% (10-Q).",
    "p_da": "FY2025: 361.4 / 2,390.1 beginning PP&E = 15.1%.",
    "p_tax": "Management guidance: 24%-26% underlying rate for 2026 (Q3 2026 earnings release).",
    "p_yield": "FY2025: 73.7 / (778.4 + 1,542.4) = 3.2%.",
    "capex_unit": "FY2025 capex 666.3 for 334 openings; assume ~$1.6mm per new unit, rising with construction inflation.",
    "p_maint": "2026E higher: 9M 2026 capex already 640.6 (10-Q).",
    "mincash": "Cash above this level is returned via buybacks (cash sweep).",
}

# ===========================================================================
# Drivers sheet
# ===========================================================================
ws = wb.create_sheet(DR)
setup(ws, "Drivers and Assumptions", "Blue = hardcoded input you can change. Black = formula. Green = link to another sheet. Historical columns show what actually happened.")
year_header(ws, 5)
pct_rows = {"unit_g", "rpu_g", "p_food", "p_labor", "p_occ", "p_otherop", "p_ga", "p_preopen", "p_impair", "p_da",
            "p_tax", "p_sbc", "p_yield", "p_maint", "p_capex", "p_prepaid", "p_payroll", "p_accrued", "p_unearned"}
units = {"units_beg": "#", "openings": "#", "closures": "#", "units_end": "#", "units_avg": "#", "rpu": "$mm",
         "revenue": "$mm", "capex_unit": "$mm", "capex": "$mm", "d_ar": "days", "d_inv": "days", "d_ap": "days",
         "invest": "$mm", "mincash": "$mm", "bb_price": "$/sh"}


def isr(key, y, here=None):
    return ref(IS, key, COL[y], here)


def bsr(key, y, here=None):
    return ref(BS, key, COL[y], here)


def cfr(key, y, here=None):
    return ref(CF, key, COL[y], here)


def drr(key, y, here=None):
    return ref(DR, key, COL[y], here)


def dr_formula(key, y):
    c, p = COL[y], PREV[y]
    h = DR
    i = y - 2026
    if key in INP and y in PROJ:
        return INP[key][i]
    rr = R[DR]
    if key == "units_beg":
        return f"={p}{rr['units_end']}" if y >= 2024 else None
    if key == "openings":
        return f"={sd('openings', y)}" if y in (2024, 2025) else None
    if key == "closures":
        return f"={sd('closures', y)}" if y in (2024, 2025) else None
    if key == "units_end":
        if y in HIST:
            return f"={sd('units_end', y)}"
        return f"=SUM({c}{rr['units_beg']}:{c}{rr['closures']})"
    if key == "unit_g":
        return f"={c}{rr['units_end']}/{p}{rr['units_end']}-1" if y >= 2024 else None
    if key == "units_avg":
        return f"=AVERAGE({c}{rr['units_beg']},{c}{rr['units_end']})" if y >= 2024 else None
    if key == "rpu":
        if y in (2024, 2025):
            return f"={isr('revenue', y)}/{c}{rr['units_avg']}"
        if y in PROJ:
            return f"={p}{rr['rpu']}*(1+{c}{rr['rpu_g']})"
        return None
    if key == "rpu_g":
        return f"={c}{rr['rpu']}/{p}{rr['rpu']}-1" if y == 2025 else None
    if key == "revenue":
        if y in HIST:
            return f"={isr('revenue', y)}"
        return f"={c}{rr['units_avg']}*{c}{rr['rpu']}"
    hist_ratio = {
        "p_food": "food", "p_labor": "labor", "p_occ": "occ", "p_otherop": "otherop", "p_ga": "ga",
        "p_preopen": "preopen", "p_impair": "impair",
    }
    if key in hist_ratio:
        return f"={isr(hist_ratio[key], y)}/{isr('revenue', y)}"
    if key == "p_da":
        return f"={isr('da', y)}/{bsr('ppe', y-1)}" if y >= 2024 else None
    if key == "p_tax":
        return f"={isr('tax', y)}/{isr('pretax', y)}"
    if key == "p_sbc":
        return f"={cfr('sbc', y)}/{isr('revenue', y)}"
    if key == "p_yield":
        return f"={isr('intinc', y)}/({bsr('cash', y-1)}+{bsr('invest', y-1)})" if y >= 2024 else None
    if key == "capex_unit":
        return None
    if key == "p_maint":
        return None
    if key == "capex":
        if y in HIST:
            return f"=-{cfr('capex', y)}"
        return f"={c}{rr['openings']}*{c}{rr['capex_unit']}+{c}{rr['p_maint']}*{c}{rr['revenue']}"
    if key == "p_capex":
        return f"={c}{rr['capex']}/{isr('revenue', y)}"
    if key == "d_ar":
        return f"={bsr('ar', y)}/{isr('revenue', y)}*365"
    if key == "d_inv":
        return f"={bsr('inv', y)}/{isr('food', y)}*365"
    if key == "d_ap":
        return f"={bsr('ap', y)}/{isr('food', y)}*365"
    if key == "p_prepaid":
        return f"={bsr('prepaid', y)}/{isr('revenue', y)}"
    if key == "p_payroll":
        return f"={bsr('payroll', y)}/{isr('revenue', y)}"
    if key == "p_accrued":
        return f"={bsr('accrued', y)}/{isr('revenue', y)}"
    if key == "p_unearned":
        return f"={bsr('unearned', y)}/{isr('revenue', y)}"
    if key == "invest":
        if y in HIST:
            return f"={bsr('invest', y)}"
        if y == 2026:
            return f"=('{SD}'!F{R[SD]['invcur']}+'{SD}'!F{R[SD]['invlt']})/1000"
        return f"={p}{rr['invest']}"
    if key == "mincash":
        return None
    if key == "bb_price":
        if y == 2026:
            return f"={ref(WC, 'price', 'C')}"
        if y in PROJ:
            return f"={p}{rr['bb_price']}*(1+{ref(WC, 'ke', 'C', absolute=True)})"
        return None
    return None


def fmt_for(key, sheet):
    if key in pct_rows or key.endswith("_g") or key.endswith("_m") or key == "tax_r":
        return F_PCT
    if key.startswith("d_"):
        return F_DAYS
    if key in ("units_beg", "openings", "closures", "units_end", "units_avg"):
        return F_INT
    if key in ("bb_price", "eps"):
        return F_PS
    if key == "rpu" or key == "capex_unit":
        return '#,##0.000_);(#,##0.000)'
    return F_MM


def write_rows(ws, sheet, items, fn, bold_keys=(), top_border=(), notes=None, units_map=None):
    for it in items:
        key = it[0]
        if not key:
            continue
        r = R[sheet][key]
        label = it[1]
        a = ws[f"A{r}"]
        a.value = label
        if key.startswith("h_"):
            a.font = font(name=SERIF, bold=True, size=11)
            continue
        a.font = font(bold=key in bold_keys, italic=label.startswith("   "))
        if units_map and key in units_map:
            ws[f"B{r}"] = units_map[key]
            ws[f"B{r}"].font = font(size=9, color="595959")
        for y in YEARS:
            v = fn(key, y)
            if v is None:
                continue
            cell = put(ws, f"{COL[y]}{r}", v, fmt_for(key, sheet), bold=key in bold_keys)
            if key in top_border:
                cell.border = Border(top=thin)
            if notes and key in notes and y == 2026:
                cell.comment = Comment(notes[key], "Model")
        if key in top_border:
            ws[f"A{r}"].border = Border(top=thin)
            ws[f"B{r}"].border = Border(top=thin)


write_rows(ws, DR, dr_items, dr_formula, bold_keys=("units_end", "revenue", "capex"),
           top_border=("units_end", "revenue", "capex"), notes=INP_NOTE, units_map=units)
ws.freeze_panes = "C6"

# ===========================================================================
# Income statement
# ===========================================================================


def is_formula(key, y):
    c, p = COL[y], PREV[y]
    rr = R[IS]
    pct_map = {"food": "p_food", "labor": "p_labor", "occ": "p_occ", "otherop": "p_otherop", "ga": "p_ga",
               "preopen": "p_preopen", "impair": "p_impair"}
    if key == "revenue":
        return f"={sd('rev', y)}/1000" if y in HIST else f"={drr('revenue', y)}"
    if key == "rev_g":
        return f"={c}{rr['revenue']}/{p}{rr['revenue']}-1" if y > 2023 else None
    if key in pct_map:
        return f"={sd(key, y)}/1000" if y in HIST else f"={c}{rr['revenue']}*{drr(pct_map[key], y)}"
    if key == "da":
        return f"={sd('da', y)}/1000" if y in HIST else f"={drr('p_da', y)}*{bsr('ppe', y-1)}"
    if key == "rest_costs":
        return f"=SUM({c}{rr['food']}:{c}{rr['otherop']})"
    if key == "rlm":
        return f"=1-{c}{rr['rest_costs']}/{c}{rr['revenue']}"
    if key == "totexp":
        return f"={c}{rr['rest_costs']}+SUM({c}{rr['ga']}:{c}{rr['impair']})"
    if key == "ebit":
        return f"={c}{rr['revenue']}-{c}{rr['totexp']}"
    if key == "ebit_m":
        return f"={c}{rr['ebit']}/{c}{rr['revenue']}"
    if key == "intinc":
        if y in HIST:
            return f"={sd('intinc', y)}/1000"
        return f"={drr('p_yield', y)}*({bsr('cash', y-1)}+{bsr('invest', y-1)})"
    if key == "pretax":
        return f"={c}{rr['ebit']}+{c}{rr['intinc']}"
    if key == "tax":
        return f"={sd('tax', y)}/1000" if y in HIST else f"={c}{rr['pretax']}*{drr('p_tax', y)}"
    if key == "tax_r":
        return f"={c}{rr['tax']}/{c}{rr['pretax']}"
    if key == "ni":
        return f"={c}{rr['pretax']}-{c}{rr['tax']}"
    if key == "ni_m":
        return f"={c}{rr['ni']}/{c}{rr['revenue']}"
    if key == "ebitda":
        return f"={c}{rr['ebit']}+{c}{rr['da']}"
    if key == "ebitda_m":
        return f"={c}{rr['ebitda']}/{c}{rr['revenue']}"
    if key == "dilsh":
        if y in HIST:
            return f"={sd('dilsh', y)}/1000"
        if y == 2026:
            return f"={ref(WC, 'dilsh', 'C')}+{cfr('buyback', y)}/{drr('bb_price', y)}/2"
        return f"={p}{rr['dilsh']}+({cfr('buyback', y-1)}/{drr('bb_price', y-1)}+{cfr('buyback', y)}/{drr('bb_price', y)})/2"
    if key == "eps":
        return f"={c}{rr['ni']}/{c}{rr['dilsh']}"
    return None


ws = wb.create_sheet(IS)
setup(ws, "Income Statement", "Chipotle Mexican Grill, Inc. Fiscal years ending December 31.")
year_header(ws, 5)
write_rows(ws, IS, is_items, is_formula, bold_keys=("revenue", "ebit", "ni", "ebitda"),
           top_border=("rest_costs", "totexp", "ebit", "pretax", "ni"))
r = R[IS]["dilsh"]
ws[f"A{r}"].comment = Comment("Projected shares fall as buybacks retire stock. 2026E starts from the Oct 26, 2026 share count (10-Q cover) and uses half-year timing for repurchases.", "Model")
ws.freeze_panes = "C6"

# ===========================================================================
# Balance sheet
# ===========================================================================


def bs_formula(key, y):
    c, p = COL[y], PREV[y]
    rr = R[BS]
    grow = f"(1+{drr('unit_g', y)})"
    if y in HIST:
        m = {"cash": f"={sd('cash', y)}/1000",
             "invest": f"=({sd('invcur', y)}+{sd('invlt', y)})/1000",
             "apic": f"=({sd('common', y)}+{sd('apic', y)})/1000"}
        if key in m:
            return m[key]
        if key in ("ar", "inv", "prepaid", "taxrec", "ppe", "rou", "gw", "othera", "ap", "payroll", "accrued",
                   "unearned", "leasecur", "leasenc", "dtl", "otherl", "treas", "aoci", "re"):
            return f"={sd(key, y)}/1000"
    else:
        m = {
            "cash": f"={cfr('end', y)}",
            "invest": f"={drr('invest', y)}",
            "ar": f"={drr('d_ar', y)}/365*{isr('revenue', y)}",
            "inv": f"={drr('d_inv', y)}/365*{isr('food', y)}",
            "prepaid": f"={drr('p_prepaid', y)}*{isr('revenue', y)}",
            "taxrec": f"={p}{rr['taxrec']}",
            "ppe": f"={p}{rr['ppe']}+{drr('capex', y)}-{isr('da', y)}-{isr('impair', y)}",
            "rou": f"={p}{rr['rou']}*{grow}",
            "gw": f"={p}{rr['gw']}",
            "othera": f"={p}{rr['othera']}",
            "ap": f"={drr('d_ap', y)}/365*{isr('food', y)}",
            "payroll": f"={drr('p_payroll', y)}*{isr('revenue', y)}",
            "accrued": f"={drr('p_accrued', y)}*{isr('revenue', y)}",
            "unearned": f"={drr('p_unearned', y)}*{isr('revenue', y)}",
            "leasecur": f"={p}{rr['leasecur']}*{grow}",
            "leasenc": f"={p}{rr['leasenc']}*{grow}",
            "dtl": f"={p}{rr['dtl']}",
            "otherl": f"={p}{rr['otherl']}",
            "apic": f"={p}{rr['apic']}+{cfr('sbc', y)}",
            "treas": f"={p}{rr['treas']}",
            "aoci": f"={p}{rr['aoci']}",
            "re": f"={p}{rr['re']}+{isr('ni', y)}+{cfr('buyback', y)}",
        }
        if key in m:
            return m[key]
    if key == "tota":
        return f"=SUM({c}{rr['cash']}:{c}{rr['othera']})"
    if key == "totl":
        return f"=SUM({c}{rr['ap']}:{c}{rr['otherl']})"
    if key == "tote":
        return f"=SUM({c}{rr['apic']}:{c}{rr['re']})"
    if key == "totle":
        return f"={c}{rr['totl']}+{c}{rr['tote']}"
    if key == "check":
        return f"=ROUND({c}{rr['tota']}-{c}{rr['totle']},3)"
    return None


ws = wb.create_sheet(BS)
setup(ws, "Balance Sheet", "At December 31. Restricted cash is shown with cash so the balance sheet ties to the cash flow statement.")
year_header(ws, 5)
write_rows(ws, BS, bs_items, bs_formula, bold_keys=("tota", "totl", "tote", "totle", "check"),
           top_border=("tota", "totl", "tote"))
ws[f"A{R[BS]['re']}"].comment = Comment("Chipotle retires repurchased shares and charges the cost to retained earnings, so buybacks reduce this line.", "Model")
ws[f"A{R[BS]['rou']}"].comment = Comment("Lease assets and lease liabilities grow with the restaurant count. New leases are non-cash; the cash rent runs through occupancy expense.", "Model")
ws.freeze_panes = "C6"

# ===========================================================================
# Cash flow
# ===========================================================================


def cf_formula(key, y):
    c, p = COL[y], PREV[y]
    rr = R[CF]
    if y in HIST:
        m = {
            "ni": f"={isr('ni', y)}",
            "da": f"={isr('da', y)}",
            "sbc": f"={sd('cf_sbc', y)}/1000",
            "deftax": f"={sd('cf_deftax', y)}/1000",
            "impair": f"={sd('cf_impair', y)}/1000",
            "othnc": f"=({sd('cf_credit', y)}+{sd('cf_other', y)})/1000",
            "ar": f"={sd('cf_ar', y)}/1000",
            "inv": f"={sd('cf_inv', y)}/1000",
            "prepaid": f"={sd('cf_prepaid', y)}/1000",
            "taxrec": f"={sd('cf_tax', y)}/1000",
            "othera": f"={sd('cf_othera', y)}/1000",
            "ap": f"={sd('cf_ap', y)}/1000",
            "payroll": f"={sd('cf_payroll', y)}/1000",
            "accrued": f"={sd('cf_accrued', y)}/1000",
            "unearned": f"={sd('cf_unearned', y)}/1000",
            "lease": f"=({sd('cf_rou', y)}+{sd('cf_leasel', y)})/1000",
            "otherl": f"={sd('cf_otherl', y)}/1000",
            "capex": f"={sd('capex', y)}/1000",
            "netinv": f"=({sd('cf_invbuy', y)}+{sd('cf_invmat', y)})/1000",
            "othi": f"={sd('cf_eqsale', y)}/1000",
            "buyback": f"={sd('buyback', y)}/1000",
            "othf": f"=({sd('cf_withh', y)}+{sd('cf_finoth', y)})/1000",
            "fx": f"={sd('cf_fx', y)}/1000",
            "beg": f"={sd('cash_beg', y)}/1000",
            "chk_cfo": f"=ROUND({c}{rr['cfo']}-{sd('cfo', y)}/1000,3)",
        }
    else:
        m = {
            "ni": f"={isr('ni', y)}",
            "da": f"={isr('da', y)}",
            "sbc": f"={drr('p_sbc', y)}*{isr('revenue', y)}",
            "deftax": f"={bsr('dtl', y)}-{bsr('dtl', y-1)}",
            "impair": f"={isr('impair', y)}",
            "othnc": "=0",
            "ar": f"={bsr('ar', y-1)}-{bsr('ar', y)}",
            "inv": f"={bsr('inv', y-1)}-{bsr('inv', y)}",
            "prepaid": f"={bsr('prepaid', y-1)}-{bsr('prepaid', y)}",
            "taxrec": f"={bsr('taxrec', y-1)}-{bsr('taxrec', y)}",
            "othera": f"={bsr('othera', y-1)}-{bsr('othera', y)}",
            "ap": f"={bsr('ap', y)}-{bsr('ap', y-1)}",
            "payroll": f"={bsr('payroll', y)}-{bsr('payroll', y-1)}",
            "accrued": f"={bsr('accrued', y)}-{bsr('accrued', y-1)}",
            "unearned": f"={bsr('unearned', y)}-{bsr('unearned', y-1)}",
            "lease": f"=({bsr('leasecur', y)}+{bsr('leasenc', y)}-{bsr('leasecur', y-1)}-{bsr('leasenc', y-1)})-({bsr('rou', y)}-{bsr('rou', y-1)})",
            "otherl": f"={bsr('otherl', y)}-{bsr('otherl', y-1)}",
            "capex": f"=-{drr('capex', y)}",
            "netinv": f"={bsr('invest', y-1)}-{bsr('invest', y)}",
            "othi": "=0",
            "buyback": f"=-MAX(0,{c}{rr['beg']}+{c}{rr['cfo']}+{c}{rr['cfi']}+{c}{rr['othf']}-{drr('mincash', y)})",
            "othf": "=0",
            "fx": "=0",
            "beg": f"={p}{rr['end']}",
        }
    if key in m:
        return m[key]
    if key == "cfo":
        return f"=SUM({c}{rr['ni']}:{c}{rr['otherl']})"
    if key == "cfi":
        return f"=SUM({c}{rr['capex']}:{c}{rr['othi']})"
    if key == "cff":
        return f"=SUM({c}{rr['buyback']}:{c}{rr['othf']})"
    if key == "netchg":
        return f"={c}{rr['cfo']}+{c}{rr['cfi']}+{c}{rr['cff']}+{c}{rr['fx']}"
    if key == "end":
        return f"={c}{rr['beg']}+{c}{rr['netchg']}"
    if key == "fcf":
        return f"={c}{rr['cfo']}+{c}{rr['capex']}"
    if key == "chk_cash":
        return f"=ROUND({c}{rr['end']}-{bsr('cash', y)},3)"
    return None


ws = wb.create_sheet(CF)
setup(ws, "Cash Flow Statement", "Indirect method: start from net income, add back non-cash items, then adjust for working capital.")
year_header(ws, 5)
write_rows(ws, CF, cf_items, cf_formula, bold_keys=("cfo", "cfi", "cff", "end", "fcf"),
           top_border=("cfo", "cfi", "cff", "netchg"))
ws[f"A{R[CF]['buyback']}"].comment = Comment("Projected buybacks are a cash sweep: every dollar above the minimum cash balance (Drivers) is used to repurchase stock, like Chipotle has done historically.", "Model")
ws.freeze_panes = "C6"

# ===========================================================================
# WACC (single column of values in C)
# ===========================================================================
ws = wb.create_sheet(WC)
setup(ws, "WACC: Weighted Average Cost of Capital", "The discount rate: the return investors require for the risk of owning Chipotle.",
      widths={"A": 48, "B": 4, "C": 14, "D": 90})
wf = {
    "price": (f"='{SD}'!F{R[SD]['price']}", F_DOL),
    "basicsh": (f"='{SD}'!F{R[SD]['basicsh']}/1000", F_MM),
    "dilinc": (f"='{SD}'!F{R[SD]['dilinc']}/1000", F_MM),
    "dilsh": ("=C{basicsh}+C{dilinc}", F_MM),
    "mcap": ("=C{price}*C{dilsh}", F_MM),
    "debt": (0, F_MM),
    "dv": ("=C{mcap}+C{debt}", F_MM),
    "rf": (f"='{SD}'!F{R[SD]['rf']}", F_PCT2),
    "beta": (f"='{SD}'!F{R[SD]['beta']}", "0.00"),
    "erp": (f"='{SD}'!F{R[SD]['erp']}", F_PCT2),
    "ke": ("=C{rf}+C{beta}*C{erp}", F_PCT2),
    "kd": (0.055, F_PCT2),
    "t": (f"='{DR}'!{COL[2027]}{R[DR]['p_tax']}", F_PCT2),
    "kd_at": ("=C{kd}*(1-C{t})", F_PCT2),
    "we": ("=C{mcap}/C{dv}", F_PCT),
    "wd": ("=C{debt}/C{dv}", F_PCT),
    "wacc": ("=C{we}*C{ke}+C{wd}*C{kd_at}", F_PCT2),
}
wnotes = {
    "price": "Source: market close Dec 18, 2026 (see Source_Data).",
    "basicsh": "Source: cover page of 10-Q for quarter ended Sep 30, 2026.",
    "dilinc": "Source: Q3 2026 10-Q, dilutive stock awards in EPS note.",
    "debt": "Chipotle has no funded debt (LongTermDebt = 0 in the 10-K). Operating leases are kept as operating costs (rent is inside EBIT), so they are NOT added as debt here.",
    "rf": "10-year Treasury, matched to the long life of the cash flows.",
    "beta": "From stockanalysis.com; window not stated on the page. Change here to test sensitivity.",
    "erp": "Damodaran implied ERP for the S&P 500 at the start of 2026.",
    "kd": "Illustrative only. With zero debt this has no effect on WACC.",
    "wacc": "With no debt, WACC equals the cost of equity.",
}
for it in wacc_items:
    key = it[0]
    if not key:
        continue
    r = R[WC][key]
    ws[f"A{r}"] = it[1]
    if key.startswith("h_"):
        ws[f"A{r}"].font = font(name=SERIF, bold=True, size=11)
        continue
    ws[f"A{r}"].font = font(bold=key in ("ke", "wacc", "dilsh"))
    v, f = wf[key]
    if isinstance(v, str):
        v = v.format(**{k: R[WC][k] for k in R[WC]})
    cell = put(ws, f"C{r}", v, f, bold=key in ("ke", "wacc"))
    if key == "wacc":
        cell.border = Border(top=thin, bottom=Side(style="double"))
    if key in wnotes:
        ws[f"D{r}"] = wnotes[key]
        ws[f"D{r}"].font = font(size=9, italic=True, color="595959")

# ===========================================================================
# DCF
# ===========================================================================
DCF_YEARS = [y for y in PROJ if y >= 2027]
dcf_rows = layout(DCF, 6, [
    ("h_fcf", "UNLEVERED FREE CASH FLOW ($mm)"),
    ("revenue", "Revenue"),
    ("ebit", "EBIT"),
    ("taxes", "(–) Taxes on EBIT"),
    ("nopat", "NOPAT (net operating profit after tax)"),
    ("da", "(+) Depreciation and amortization"),
    ("impair", "(+) Impairment and closure costs (non-cash)"),
    ("capex", "(–) Capital expenditures"),
    ("nwc", "(+/–) Change in working capital and other operating items"),
    ("ufcf", "Unlevered free cash flow"),
    ("ufcf_g", "   Growth"),
    (None, ""),
    ("t", "Year number (from Dec 31, 2026)"),
    ("dp", "Discount period"),
    ("df", "Discount factor"),
    ("pv", "Present value of free cash flow"),
])
first_dcf_row = max(R[DCF].values()) + 2
dcf_inputs = layout(DCF, first_dcf_row, [
    ("h_inp", "VALUATION INPUTS"),
    ("val_date", "Valuation date"),
    ("wacc", "Discount rate (WACC)"),
    ("g", "Terminal growth rate (perpetuity)"),
    ("midyear", "Mid-year convention (1 = on, 0 = off)"),
    ("exitm", "Exit EV / EBITDA multiple (cross-check)"),
    ("ronic", "Return on new invested capital in perpetuity"),
    ("s_w", "Sensitivity step: WACC"),
    ("s_g", "Sensitivity step: terminal growth"),
    ("s_m", "Sensitivity step: exit multiple"),
    (None, ""),
    ("h_gg", "PERPETUITY GROWTH METHOD"),
    ("sum_pv", "Sum of PV of free cash flows (2027E–2035E)"),
    ("nopat_t", "Terminal-year NOPAT = 2035E NOPAT x (1 + g)"),
    ("reinv", "(–) Reinvestment needed to grow = NOPAT x g / RONIC"),
    ("fcf_t", "Normalized terminal-year free cash flow"),
    ("tv", "Terminal value at end of 2035E"),
    ("pv_tv", "PV of terminal value"),
    ("ev", "Enterprise value"),
    ("tv_pct", "   Terminal value as % of enterprise value"),
    ("cash", "(+) Cash and investments (2026E year end)"),
    ("debt", "(–) Debt"),
    ("eqv", "Equity value"),
    ("dilsh", "Diluted shares outstanding (mm)"),
    ("px", "Implied value per share"),
    ("cur", "Current share price"),
    ("updown", "Upside / (downside)"),
    ("impl_mult", "Implied exit EV / EBITDA multiple"),
    (None, ""),
    ("h_em", "EXIT MULTIPLE METHOD (CROSS-CHECK)"),
    ("tv_em", "Terminal value = 2035E EBITDA x multiple"),
    ("pv_tv_em", "PV of terminal value"),
    ("ev_em", "Enterprise value"),
    ("px_em", "Implied value per share"),
])

ws = wb.create_sheet(DCF)
setup(ws, "Discounted Cash Flow Valuation", "Value today = sum of future free cash flows, each shrunk back to today at the WACC, plus a terminal value for everything after 2035.")
year_header(ws, 5)
rr = R[DCF]
for it in dcf_rows:
    key = it[0]
    if not key:
        continue
    r = rr[key]
    ws[f"A{r}"] = it[1]
    if key.startswith("h_"):
        ws[f"A{r}"].font = font(name=SERIF, bold=True, size=11)
        continue
    ws[f"A{r}"].font = font(bold=key in ("ufcf", "nopat", "pv"), italic=it[1].startswith("   "))
    for y in DCF_YEARS + [2026]:
        if y == 2026 and key not in ("revenue", "ebit", "taxes", "nopat", "da", "impair", "capex", "nwc", "ufcf"):
            continue
        c, p = COL[y], PREV[y]
        f = {
            "revenue": f"={isr('revenue', y)}",
            "ebit": f"={isr('ebit', y)}",
            "taxes": f"=-{c}{rr['ebit']}*{drr('p_tax', y)}",
            "nopat": f"={c}{rr['ebit']}+{c}{rr['taxes']}",
            "da": f"={isr('da', y)}",
            "impair": f"={isr('impair', y)}",
            "capex": f"={cfr('capex', y)}",
            "nwc": f"=SUM({cfr('ar', y)}:{COL[y]}{R[CF]['otherl']})",
            "ufcf": f"=SUM({c}{rr['nopat']}:{c}{rr['nwc']})",
            "ufcf_g": f"={c}{rr['ufcf']}/{p}{rr['ufcf']}-1",
            "t": f"=N({p}{rr['t']})+1",
            "dp": f"={c}{rr['t']}-0.5*$C${rr['midyear']}",
            "df": f"=1/(1+$C${rr['wacc']})^{c}{rr['dp']}",
            "pv": f"={c}{rr['ufcf']}*{c}{rr['df']}",
        }[key]
        fm = F_PCT if key == "ufcf_g" else ("0.00" if key in ("t", "dp") else ("0.0000" if key == "df" else F_MM))
        cell = put(ws, f"{c}{r}", f, fm, bold=key in ("ufcf", "pv"))
        if key in ("nopat", "ufcf"):
            cell.border = Border(top=thin)
    if key in ("nopat", "ufcf"):
        ws[f"A{r}"].border = Border(top=thin)
# 2026E column greyed note
ws[f"{COL[2026]}4"] = "Base year (not discounted)"
ws[f"{COL[2026]}4"].font = font(italic=True, size=8, color="595959")
ws[f"{COL[2023]}4"] = None
for y in HIST:
    ws.column_dimensions[COL[y]].hidden = True
ws[f"A{rr['nwc']}"].comment = Comment("Sum of the working-capital and operating-lease lines on the Cash_Flow sheet. Positive = cash released. Chipotle is paid by customers right away but pays suppliers in ~22 days, and gift cards are cash in advance, so growth releases cash.", "Model")
ws[f"A{rr['ufcf']}"].comment = Comment("Stock-based compensation is NOT added back: it is treated as a real cost of paying employees (the more conservative, Damodaran-style choice).", "Model")

F, L = COL[2027], COL[2035]
inp = {
    "val_date": (__import__("datetime").datetime(2026, 12, 31), "mmm d, yyyy"),
    "wacc": (f"={ref(WC, 'wacc', 'C')}", F_PCT2),
    "g": (0.03, F_PCT2),
    "midyear": (1, "0"),
    "exitm": (15.0, F_X),
    "ronic": (0.20, F_PCT),
    "s_w": (0.005, F_PCT2),
    "s_g": (0.005, F_PCT2),
    "s_m": (1.5, F_X),
    "nopat_t": (f"={L}{rr['nopat']}*(1+C{rr['g']})", F_MM),
    "reinv": (f"=-C{rr['nopat_t']}*C{rr['g']}/C{rr['ronic']}", F_MM),
    "fcf_t": (f"=C{rr['nopat_t']}+C{rr['reinv']}", F_MM),
    "sum_pv": (f"=SUM({F}{rr['pv']}:{L}{rr['pv']})", F_MM),
    "tv": (f"=C{rr['fcf_t']}/(C{rr['wacc']}-C{rr['g']})", F_MM),
    "pv_tv": (f"=C{rr['tv']}/(1+C{rr['wacc']})^{L}{rr['t']}", F_MM),
    "ev": (f"=C{rr['sum_pv']}+C{rr['pv_tv']}", F_MM),
    "tv_pct": (f"=C{rr['pv_tv']}/C{rr['ev']}", F_PCT),
    "cash": (f"={bsr('cash', 2026)}+{bsr('invest', 2026)}", F_MM),
    "debt": (f"={ref(WC, 'debt', 'C')}", F_MM),
    "eqv": (f"=C{rr['ev']}+C{rr['cash']}-C{rr['debt']}", F_MM),
    "dilsh": (f"={ref(WC, 'dilsh', 'C')}", F_MM),
    "px": (f"=C{rr['eqv']}/C{rr['dilsh']}", F_PS),
    "cur": (f"={ref(WC, 'price', 'C')}", F_PS),
    "updown": (f"=C{rr['px']}/C{rr['cur']}-1", F_PCT),
    "impl_mult": (f"=C{rr['tv']}/{isr('ebitda', 2035)}", F_X),
    "tv_em": (f"={isr('ebitda', 2035)}*C{rr['exitm']}", F_MM),
    "pv_tv_em": (f"=C{rr['tv_em']}/(1+C{rr['wacc']})^{L}{rr['t']}", F_MM),
    "ev_em": (f"=C{rr['sum_pv']}+C{rr['pv_tv_em']}", F_MM),
    "px_em": (f"=(C{rr['ev_em']}+C{rr['cash']}-C{rr['debt']})/C{rr['dilsh']}", F_PS),
}
dnotes = {
    "val_date": "Cash flows from 2027 onward are discounted back to the end of 2026.",
    "g": "Long-run growth should not exceed long-run nominal GDP growth (about 3-4%).",
    "midyear": "Cash arrives through the year, not all on Dec 31, so each year is discounted half a year less.",
    "exitm": "Mature restaurant chains have traded around 12-18x EBITDA. Used only as a cross-check.",
    "tv": "Gordon growth: next year's normalized cash flow / (WACC – g). Discounted from the end of 2035 (conservative; some banks use 8.5 years with mid-year on).",
    "ronic": "To grow forever at g, the company must keep reinvesting g / RONIC of its profit. Chipotle earns high returns on new restaurants; 20% is an assumption.",
    "fcf_t": "Normalized so the forever-year does not assume working-capital inflows or the 2035E capex/D&A mix continue unchanged (Damodaran approach).",
    "s_w": "Step sizes for the sensitivity tables below.",
    "cash": "Chipotle's projected cash and investment securities at Dec 31, 2026 (Balance_Sheet).",
}
for it in dcf_inputs:
    key = it[0]
    if not key:
        continue
    r = rr[key]
    ws[f"A{r}"] = it[1]
    if key.startswith("h_"):
        ws[f"A{r}"].font = font(name=SERIF, bold=True, size=11)
        continue
    ws[f"A{r}"].font = font(bold=key in ("ev", "eqv", "px", "ev_em", "px_em"), italic=it[1].startswith("   "))
    v, f = inp[key]
    color = BLUE if key == "val_date" else None
    cell = put(ws, f"C{r}", v, f, bold=key in ("ev", "eqv", "px", "px_em"), color=color)
    if key in ("ev", "px", "ev_em", "px_em"):
        cell.border = Border(top=thin)
    if key in dnotes:
        ws[f"D{r}"] = dnotes[key]
        ws[f"D{r}"].font = font(size=9, italic=True, color="595959")

# Sensitivity tables (pure formulas, no Excel data tables needed)
s0 = max(rr.values()) + 3
R[DCF]["sens1"] = s0
ws[f"A{s0}"] = "SENSITIVITY: VALUE PER SHARE, WACC (down) vs. TERMINAL GROWTH (across)"
ws[f"A{s0}"].font = font(name=SERIF, bold=True, size=11)
fcf_rng = f"${F}${rr['ufcf']}:${L}${rr['ufcf']}"
dp_rng = f"${F}${rr['dp']}:${L}${rr['dp']}"
wsteps = [-2, -1, 0, 1, 2]
gsteps = [-2, -1, 0, 1, 2]
hr = s0 + 1
ws[f"B{hr}"] = "WACC \\ g"
ws[f"B{hr}"].font = font(italic=True, size=9)
gcols = ["C", "D", "E", "F", "G"]
for j, gs in enumerate(gsteps):
    put(ws, f"{gcols[j]}{hr}", f"=$C${rr['g']}+({gs})*$C${rr['s_g']}", F_PCT, bold=True)
    ws[f"{gcols[j]}{hr}"].border = Border(bottom=thin)
for i, wst in enumerate(wsteps):
    r = hr + 1 + i
    put(ws, f"B{r}", f"=$C${rr['wacc']}+({wst})*$C${rr['s_w']}", F_PCT2, bold=True)
    for j in range(5):
        gc = f"{gcols[j]}${hr}"
        wc = f"$B{r}"
        f = (f"=(SUMPRODUCT({fcf_rng},1/(1+{wc})^{dp_rng})"
             f"+${L}${rr['nopat']}*(1+{gc})*(1-{gc}/$C${rr['ronic']})/({wc}-{gc})/(1+{wc})^${L}${rr['t']}"
             f"+$C${rr['cash']}-$C${rr['debt']})/$C${rr['dilsh']}")
        put(ws, f"{gcols[j]}{r}", f, F_PS)

s1 = hr + 8
ws[f"A{s1}"] = "SENSITIVITY: VALUE PER SHARE, WACC (down) vs. EXIT MULTIPLE (across)"
ws[f"A{s1}"].font = font(name=SERIF, bold=True, size=11)
hr2 = s1 + 1
ws[f"B{hr2}"] = "WACC \\ x"
ws[f"B{hr2}"].font = font(italic=True, size=9)
msteps = [-2, -1, 0, 1, 2]
for j, ms in enumerate(msteps):
    put(ws, f"{gcols[j]}{hr2}", f"=$C${rr['exitm']}+({ms})*$C${rr['s_m']}", F_X, bold=True)
    ws[f"{gcols[j]}{hr2}"].border = Border(bottom=thin)
for i, wst in enumerate(wsteps):
    r = hr2 + 1 + i
    put(ws, f"B{r}", f"=$C${rr['wacc']}+({wst})*$C${rr['s_w']}", F_PCT2, bold=True)
    for j in range(5):
        mc = f"{gcols[j]}${hr2}"
        wc = f"$B{r}"
        f = (f"=(SUMPRODUCT({fcf_rng},1/(1+{wc})^{dp_rng})"
             f"+{ref(IS, 'ebitda', L, absolute=True)}*{mc}/(1+{wc})^${L}${rr['t']}"
             f"+$C${rr['cash']}-$C${rr['debt']})/$C${rr['dilsh']}")
        put(ws, f"{gcols[j]}{r}", f, F_PS)
ws.column_dimensions["D"].width = 11
ws.freeze_panes = "C6"

# ===========================================================================
# Cover
# ===========================================================================
ws = wb.create_sheet("Cover", 0)
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 44
ws.column_dimensions["C"].width = 16
ws.column_dimensions["D"].width = 90
ws["B2"] = "Chipotle Mexican Grill, Inc. (NYSE: CMG)"
ws["B2"].font = font(name=SERIF, size=20, bold=True)
ws["B3"] = "Three-statement model and discounted cash flow valuation"
ws["B3"].font = font(name=SERIF, size=13, italic=True)
ws["B4"] = "Historicals: SEC EDGAR 10-K filings for FY2023–FY2025 and 10-Q for Q3 2026. Market data as of Dec 18, 2026. $ in millions unless stated."
ws["B4"].font = font(size=9, color="595959")
r = 6
ws[f"B{r}"] = "VALUATION SUMMARY"
ws[f"B{r}"].font = font(name=SERIF, bold=True, size=12)
ws[f"B{r}"].border = Border(bottom=thin)
ws[f"C{r}"].border = Border(bottom=thin)
summ = [
    ("Implied value per share (perpetuity growth)", f"='{DCF}'!C{rr['px']}", F_PS),
    ("Implied value per share (exit multiple)", f"='{DCF}'!C{rr['px_em']}", F_PS),
    ("Current share price", f"='{DCF}'!C{rr['cur']}", F_PS),
    ("Upside / (downside), perpetuity method", f"='{DCF}'!C{rr['updown']}", F_PCT),
    ("Enterprise value ($mm)", f"='{DCF}'!C{rr['ev']}", F_MM),
    ("Equity value ($mm)", f"='{DCF}'!C{rr['eqv']}", F_MM),
    ("WACC", f"='{WC}'!C{R[WC]['wacc']}", F_PCT2),
    ("Terminal growth rate", f"='{DCF}'!C{rr['g']}", F_PCT2),
    ("Terminal value as % of EV", f"='{DCF}'!C{rr['tv_pct']}", F_PCT),
    ("Balance sheet balances in every year?", f"=IF(SUMPRODUCT(ABS('{BS}'!{COL[2023]}{R[BS]['check']}:{LASTC}{R[BS]['check']}))<0.01,\"Yes\",\"NO: check Balance_Sheet\")", None),
    ("Cash flow ties to balance sheet cash?", f"=IF(SUMPRODUCT(ABS('{CF}'!{COL[2023]}{R[CF]['chk_cash']}:{LASTC}{R[CF]['chk_cash']}))+SUMPRODUCT(ABS('{CF}'!{COL[2023]}{R[CF]['chk_cfo']}:{COL[2025]}{R[CF]['chk_cfo']}))<0.01,\"Yes\",\"NO: check Cash_Flow\")", None),
    ("10-K source data internally consistent?", f"=IF(SUMPRODUCT(ABS('{SD}'!C{R[SD]['_chk_first']}:E{R[SD]['_chk_last']}))<1,\"Yes\",\"NO: check Source_Data\")", None),
]
for i, (lab, f, fm) in enumerate(summ):
    rr2 = r + 1 + i
    ws[f"B{rr2}"] = lab
    ws[f"B{rr2}"].font = font()
    put(ws, f"C{rr2}", f, fm)
    ws[f"C{rr2}"].alignment = Alignment(horizontal="right")
r = r + len(summ) + 2
ws[f"B{r}"] = "HOW THE WORKBOOK FLOWS"
ws[f"B{r}"].font = font(name=SERIF, bold=True, size=12)
ws[f"B{r}"].border = Border(bottom=thin)
ws[f"C{r}"].border = Border(bottom=thin)
flow = [
    ("Walkthrough", "Start here: every calculation explained step by step in plain English, with live numbers, plus likely interview questions."),
    ("Source_Data", "Raw 10-K / 10-Q numbers in $ thousands, typed once, with the XBRL tag and filing link for each. Market inputs too."),
    ("Drivers", "Every forecast assumption: restaurant openings, sales per restaurant, cost %, capex, working capital."),
    ("Income_Statement", "Revenue down to net income and EPS. History links to Source_Data; forecast links to Drivers."),
    ("Balance_Sheet", "Assets = liabilities + equity. Cash comes from the cash flow statement. Check row must be zero."),
    ("Cash_Flow", "Net income adjusted for non-cash items and working capital, then capex and buybacks."),
    ("WACC", "Discount rate from CAPM: risk-free rate + beta x equity risk premium. No debt, so WACC = cost of equity."),
    ("DCF", "Unlevered free cash flow 2027E–2035E, terminal value, enterprise value, value per share, sensitivity tables."),
]
for i, (s, d) in enumerate(flow):
    rr2 = r + 1 + i
    c = ws[f"B{rr2}"]
    c.value = s
    c.hyperlink = f"#'{s}'!A1"
    c.font = font(underline="single", color=BLACK)
    ws[f"D{rr2}"] = d
    ws[f"D{rr2}"].font = font(size=9)
r = r + len(flow) + 2
ws[f"B{r}"] = "COLOR CODE (banking standard)"
ws[f"B{r}"].font = font(name=SERIF, bold=True, size=12)
ws[f"B{r}"].border = Border(bottom=thin)
ws[f"C{r}"].border = Border(bottom=thin)
legend = [(BLUE, "1,234", "Blue: hardcoded input or historical number typed from a filing. Change these."),
          (BLACK, "1,234", "Black: formula calculated on the same sheet. Never type over these."),
          (GREEN, "1,234", "Green: formula that pulls from another sheet.")]
for i, (col, ex, d) in enumerate(legend):
    rr2 = r + 1 + i
    ws[f"C{rr2}"] = ex
    ws[f"C{rr2}"].font = font(color=col)
    ws[f"C{rr2}"].alignment = Alignment(horizontal="right")
    ws[f"D{rr2}"] = d
    ws[f"D{rr2}"].font = font(size=9)
r = r + len(legend) + 2
ws[f"B{r}"] = "KEY MODELING CHOICES"
ws[f"B{r}"].font = font(name=SERIF, bold=True, size=12)
ws[f"B{r}"].border = Border(bottom=thin)
ws[f"C{r}"].border = Border(bottom=thin)
choices = [
    "Valuation date is Dec 31, 2026. FY2026 is still a forecast because Q4 2026 results are not out yet; it uses the 9-month actuals in the Q3 10-Q as a guide.",
    "Revenue = average restaurants open x revenue per restaurant, the way Chipotle itself explains growth (new units + same-store sales).",
    "Operating leases stay inside EBIT as rent (occupancy). Because rent is already a cost, lease liabilities are not subtracted as debt. Doing both would double count.",
    "Stock-based compensation is treated as a real expense and not added back to free cash flow.",
    "Excess cash is swept into buybacks above a minimum cash balance, so the balance sheet always balances without a plug.",
    "Mid-year convention on: cash flows arrive through each year, so they are discounted half a period less. The terminal value is discounted a full 9 years (conservative).",
    "Terminal cash flow is normalized: to grow 3% forever Chipotle must reinvest g / RONIC of its profit, so the final year's one-off working-capital inflows are not carried into perpetuity.",
]
for i, t in enumerate(choices):
    rr2 = r + 1 + i
    ws[f"B{rr2}"] = f"{i+1}. {t}"
    ws[f"B{rr2}"].font = font(size=9)
r = r + len(choices) + 2
ws[f"B{r}"] = "SOURCES"
ws[f"B{r}"].font = font(name=SERIF, bold=True, size=12)
ws[f"B{r}"].border = Border(bottom=thin)
ws[f"C{r}"].border = Border(bottom=thin)
srcs = [("Form 10-K, FY2025 (filed Feb 4, 2026)", URL_10K25), ("Form 10-K, FY2024 (filed Feb 5, 2025)", URL_10K24),
        ("Form 10-Q, Q3 2026 (filed Oct 29, 2026)", URL_10Q), ("SEC XBRL company facts API", URL_XBRL),
        ("Share price, Dec 18, 2026 close", URL_PX), ("10-year Treasury yield, Dec 18, 2026", URL_RF),
        ("Beta", URL_BETA), ("Damodaran implied equity risk premium", URL_ERP)]
for i, (lab, u) in enumerate(srcs):
    rr2 = r + 1 + i
    ws[f"B{rr2}"] = lab
    ws[f"B{rr2}"].font = font(size=9)
    ws[f"D{rr2}"] = u
    ws[f"D{rr2}"].hyperlink = u
    ws[f"D{rr2}"].font = font(size=9, underline="single", color=BLACK)

# ---- inserted into build_model.py before the final save loop ----
# ===========================================================================
# Walkthrough sheet: every calculation explained step by step, with live numbers
# ===========================================================================
Y = 2027                       # worked example year
G_ = COL[Y]


def T(r, f="#,##0.0"):
    return f'TEXT({r},"{f}")'


def gref(sheet, key, col=None):
    return ref(sheet, key, col or G_)


def dcfc(key):
    return f"'{DCF}'!C{R[DCF][key]}"


def wc(key):
    return f"'{WC}'!C{R[WC][key]}"


PCT1, PCT2, MM, PS, X1 = "0.0%", "0.00%", "#,##0.0", "$0.00", "0.0x"

W = []  # (kind, step, title, explanation, calc_formula or None, result formula or None, result fmt, where)


def sec(title):
    W.append(("sec", None, title, None, None, None, None, None))


def row(step, title, expl, calc=None, res=None, fmt=None, where=None):
    W.append(("row", step, title, expl, calc, res, fmt, where))


sec("THE BIG IDEA")
row("0.1", "What this model answers",
    "How much is one Chipotle share really worth? A business is worth all the cash it will hand back to its owners in the future. Cash next year is worth less than cash today (you could have invested today's cash and earned a return), so we shrink each future year's cash back to today's money and add it all up.",
    None, f"={dcfc('px')}", PS, "DCF")
row("0.2", "The lemonade stand version",
    "Imagine a lemonade stand that makes $100 of spare cash a year. If you want a 10% return, you would pay about $100 / 10% = $1,000 for it today. A DCF is that same idea, done carefully year by year for a real company.",
    None, None, None, None)
row("0.3", "The five steps we followed",
    "1) Copy the real past numbers from Chipotle's official SEC filings. 2) Forecast the next 10 years with sensible assumptions. 3) Turn the forecast into free cash flow. 4) Shrink (discount) each year's cash to today using the WACC. 5) Add it up, add the cash in the bank, divide by the number of shares.",
    None, None, None, None)

sec("STEP 1: GET THE REAL NUMBERS (Source_Data)")
row("1.1", "Where the history comes from",
    "Every US public company files a 10-K (annual report) and 10-Q (quarterly report) with the SEC. We took Chipotle's FY2023-FY2025 numbers from the 10-K and the latest quarter from the Q3 2026 10-Q, through SEC EDGAR. Each number is typed once, in blue, with its official tag and link.",
    None, None, None, "Source_Data")
row("1.2", "Thousands to millions",
    "The SEC filings report in thousands of dollars. Every other sheet divides by 1,000 so the model reads in millions. Example: 2025 revenue.",
    f'={T(sd("rev", 2025), "#,##0")}&" thousand ÷ 1,000"',
    f"={ref(IS, 'revenue', COL[2025])}", MM, "Income_Statement")
row("1.3", "Sanity check on the filing",
    "Before using the data we check the 10-K adds up: assets must equal liabilities plus equity. Zero means it ties.",
    f'="Assets "&{T(sd("totassets", 2025), "#,##0")}&" – Liabilities "&{T(sd("totliab", 2025), "#,##0")}&" – Equity "&{T(sd("equity", 2025), "#,##0")}',
    f"='{SD}'!E{R[SD]['_chk_first']+2}", "#,##0", "Source_Data")

sec("STEP 2: FORECAST REVENUE (Drivers)")
row("2.1", "Count the restaurants",
    "Chipotle grows mainly by opening new restaurants. End-of-year restaurants = start of year + openings – closures.",
    f'={T(gref(DR, "units_beg"), "#,##0")}&" + "&{T(gref(DR, "openings"), "#,##0")}&" – "&{T("-"+gref(DR, "closures"), "#,##0")}',
    f"={gref(DR, 'units_end')}", "#,##0", "Drivers")
row("2.2", "Average restaurants open",
    "New restaurants open throughout the year, so they only sell for part of it. We use the average of start and end counts.",
    f'="("&{T(gref(DR, "units_beg"), "#,##0")}&" + "&{T(gref(DR, "units_end"), "#,##0")}&") ÷ 2"',
    f"={gref(DR, 'units_avg')}", "#,##0.0", "Drivers")
row("2.3", "Sales per restaurant",
    "Last year's sales per restaurant, grown by our assumption (prices up a bit, slightly more customers). This is close to what analysts call same-store sales growth.",
    f'="$"&{T(ref(DR, "rpu", COL[Y-1]), "0.000")}&"mm × (1 + "&{T(gref(DR, "rpu_g"), PCT1)}&")"',
    f"={gref(DR, 'rpu')}", "$0.000", "Drivers")
row("2.4", "Revenue",
    "Revenue = average restaurants × sales per restaurant.",
    f'={T(gref(DR, "units_avg"), "#,##0.0")}&" × $"&{T(gref(DR, "rpu"), "0.000")}&"mm"',
    f"={gref(DR, 'revenue')}", MM, "Drivers / Income_Statement")
row("2.5", "Revenue growth",
    "This year's revenue ÷ last year's – 1.",
    f'={T(gref(IS, "revenue"), "#,##0.0")}&" ÷ "&{T(ref(IS, "revenue", COL[Y-1]), "#,##0.0")}&" – 1"',
    f"={gref(IS, 'rev_g')}", PCT1, "Income_Statement")

sec("STEP 3: INCOME STATEMENT (did the company make a profit?)")
row("3.1", "Costs as a % of revenue",
    "Each restaurant cost (food, labor, rent, other) is forecast as a percentage of revenue, set close to what Chipotle actually spent recently. Example: food.",
    f'={T(gref(IS, "revenue"), "#,##0.0")}&" × "&{T(gref(DR, "p_food"), PCT1)}',
    f"={gref(IS, 'food')}", MM, "Income_Statement")
row("3.2", "Restaurant-level margin",
    "What is left from each $1 of sales after paying for food, staff, rent and running the restaurant. Restaurant investors watch this closely.",
    f'="1 – "&{T(gref(IS, "rest_costs"), "#,##0.0")}&" ÷ "&{T(gref(IS, "revenue"), "#,##0.0")}',
    f"={gref(IS, 'rlm')}", PCT1, "Income_Statement")
row("3.3", "Depreciation (D&A)",
    "An oven bought for $10 that lasts 10 years is expensed $1 a year. That yearly charge is depreciation. We set it at 15% of last year's equipment and buildings (PP&E). It is a cost on paper, not a cash payment.",
    f'={T(gref(DR, "p_da"), PCT1)}&" × "&{T(ref(BS, "ppe", COL[Y-1]), "#,##0.0")}',
    f"={gref(IS, 'da')}", MM, "Income_Statement")
row("3.4", "EBIT (operating profit)",
    "Earnings Before Interest and Taxes: revenue minus every operating cost. This is the profit from running restaurants.",
    f'={T(gref(IS, "revenue"), "#,##0.0")}&" – "&{T(gref(IS, "totexp"), "#,##0.0")}',
    f"={gref(IS, 'ebit')}", MM, "Income_Statement")
row("3.5", "Interest income",
    "Chipotle has no loans, but it earns interest on its spare cash. We use last year's balance so the model does not go in circles.",
    f'={T(gref(DR, "p_yield"), PCT1)}&" × ("&{T(ref(BS, "cash", COL[Y-1]), "#,##0.0")}&" + "&{T(ref(BS, "invest", COL[Y-1]), "#,##0.0")}&")"',
    f"={gref(IS, 'intinc')}", MM, "Income_Statement")
row("3.6", "Taxes",
    "Pre-tax income × tax rate. Chipotle guided to a 24%–26% rate for 2026; we use 25%.",
    f'={T(gref(IS, "pretax"), "#,##0.0")}&" × "&{T(gref(DR, "p_tax"), PCT1)}',
    f"={gref(IS, 'tax')}", MM, "Income_Statement")
row("3.7", "Net income",
    "The bottom line: profit left for shareholders after every cost, interest and tax.",
    f'={T(gref(IS, "pretax"), "#,##0.0")}&" – "&{T(gref(IS, "tax"), "#,##0.0")}',
    f"={gref(IS, 'ni')}", MM, "Income_Statement")
row("3.8", "Earnings per share (EPS)",
    "Net income ÷ number of shares. Shares shrink each year because Chipotle buys back its own stock.",
    f'={T(gref(IS, "ni"), "#,##0.0")}&" ÷ "&{T(gref(IS, "dilsh"), "#,##0.0")}&"mm shares"',
    f"={gref(IS, 'eps')}", PS, "Income_Statement")

sec("STEP 4: BALANCE SHEET (what it owns vs. what it owes)")
row("4.1", "The rule",
    "A balance sheet is a snapshot on Dec 31. What the company owns (assets) must equal what it owes (liabilities) plus what belongs to shareholders (equity). If our check row is not zero, something is wrong.",
    f'={T(gref(BS, "tota"), "#,##0.0")}&" = "&{T(gref(BS, "totl"), "#,##0.0")}&" + "&{T(gref(BS, "tote"), "#,##0.0")}',
    f"={gref(BS, 'check')}", "0.0", "Balance_Sheet")
row("4.2", "Money customers owe (receivables)",
    "Mostly card and delivery-app payments not yet received. Measured in days of sales: about 5 days.",
    f'={T(gref(DR, "d_ar"), "0.0")}&" days ÷ 365 × "&{T(gref(IS, "revenue"), "#,##0.0")}',
    f"={gref(BS, 'ar')}", MM, "Balance_Sheet")
row("4.3", "Money Chipotle owes suppliers (payables)",
    "Chipotle pays food suppliers about 22 days after buying. That is free short-term funding.",
    f'={T(gref(DR, "d_ap"), "0.0")}&" days ÷ 365 × "&{T(gref(IS, "food"), "#,##0.0")}&" food cost"',
    f"={gref(BS, 'ap')}", MM, "Balance_Sheet")
row("4.4", "Capital expenditures (capex)",
    "Cash spent building new restaurants and fixing old ones. New units × cost per unit, plus a % of revenue for remodels and technology.",
    f'={T(gref(DR, "openings"), "#,##0")}&" × $"&{T(gref(DR, "capex_unit"), "0.00")}&"mm + "&{T(gref(DR, "p_maint"), PCT1)}&" × "&{T(gref(DR, "revenue"), "#,##0.0")}',
    f"={gref(DR, 'capex')}", MM, "Drivers")
row("4.5", "Equipment and buildings (PP&E)",
    "Last year's PP&E + new capex – depreciation – write-offs.",
    f'={T(ref(BS, "ppe", COL[Y-1]), "#,##0.0")}&" + "&{T(gref(DR, "capex"), "#,##0.0")}&" – "&{T(gref(IS, "da"), "#,##0.0")}&" – "&{T(gref(IS, "impair"), "#,##0.0")}',
    f"={gref(BS, 'ppe')}", MM, "Balance_Sheet")
row("4.6", "Leases",
    "Chipotle rents almost all of its restaurants. Accounting rules put the right to use them (asset) and the future rent owed (liability) on the balance sheet. Both grow with the number of restaurants.",
    f'={T(ref(BS, "rou", COL[Y-1]), "#,##0.0")}&" × (1 + "&{T(gref(DR, "unit_g"), PCT1)}&")"',
    f"={gref(BS, 'rou')}", MM, "Balance_Sheet")
row("4.7", "Retained earnings",
    "Profits kept in the business. Last year + net income – cash spent buying back shares.",
    f'={T(ref(BS, "re", COL[Y-1]), "#,##0.0")}&" + "&{T(gref(IS, "ni"), "#,##0.0")}&" – "&{T("-"+gref(CF, "buyback"), "#,##0.0")}',
    f"={gref(BS, 're')}", MM, "Balance_Sheet")

sec("STEP 5: CASH FLOW STATEMENT (where did the cash actually go?)")
row("5.1", "Why profit is not cash",
    "Net income includes costs that are not cash (depreciation) and ignores cash stuck in or released from day-to-day items. The cash flow statement starts from net income and fixes both.",
    None, None, None, "Cash_Flow")
row("5.2", "Add back non-cash costs",
    "Depreciation, write-offs and stock-based pay reduced profit but no cash left the building, so we add them back.",
    f'="NI "&{T(gref(CF, "ni"), "#,##0.0")}&" + D&A "&{T(gref(CF, "da"), "#,##0.0")}&" + SBC "&{T(gref(CF, "sbc"), "#,##0.0")}&" + write-offs "&{T(gref(CF, "impair"), "#,##0.0")}',
    f"=SUM({gref(CF, 'ni')}:{G_}{R[CF]['othnc']})", MM, "Cash_Flow")
row("5.3", "Working capital",
    "If an asset like receivables goes up, cash is tied up (minus). If a liability like payables or gift cards goes up, cash comes in (plus). Restaurants are paid instantly but pay suppliers later, so growth releases cash.",
    None, f"=SUM({gref(CF, 'ar')}:{G_}{R[CF]['otherl']})", MM, "Cash_Flow")
row("5.4", "Cash from operations (CFO)",
    "Net income + non-cash items + working capital changes.",
    None, f"={gref(CF, 'cfo')}", MM, "Cash_Flow")
row("5.5", "Buybacks (cash sweep)",
    "Chipotle pays no dividend; it returns spare cash by buying back shares. The model spends every dollar above a $400mm cash cushion on buybacks.",
    f'="–MAX(0, start cash "&{T(gref(CF, "beg"), "#,##0.0")}&" + CFO "&{T(gref(CF, "cfo"), "#,##0.0")}&" + investing "&{T(gref(CF, "cfi"), "#,##0.0")}&" – min cash "&{T(gref(DR, "mincash"), "#,##0")}&")"',
    f"={gref(CF, 'buyback')}", MM, "Cash_Flow")
row("5.6", "Ending cash goes to the balance sheet",
    "Start cash + all cash flows = ending cash, which becomes the cash line on the balance sheet. This is the link that makes the three statements balance.",
    f'={T(gref(CF, "beg"), "#,##0.0")}&" + "&{T(gref(CF, "netchg"), "#,##0.0")}',
    f"={gref(CF, 'end')}", MM, "Cash_Flow / Balance_Sheet")

sec("HOW THE THREE STATEMENTS CONNECT")
row("L.1", "Net income links all three",
    "Net income (bottom of the income statement) is the first line of the cash flow statement and is added to retained earnings on the balance sheet.",
    None, None, None, None)
row("L.2", "Cash links CF to BS",
    "Ending cash on the cash flow statement = cash on the balance sheet.",
    None, None, None, None)
row("L.3", "Every balance sheet change is a cash flow line",
    "D&A lowers PP&E and is added back on the cash flow; capex raises PP&E and is a cash outflow; changes in receivables, payables etc. are the working capital lines. That is why assets keep equalling liabilities + equity.",
    None, None, None, None)

sec("STEP 6: FREE CASH FLOW FOR THE DCF (DCF sheet)")
row("6.1", "NOPAT",
    "Net Operating Profit After Tax = EBIT × (1 – tax rate). We use EBIT, not net income, so the value does not depend on how the company is financed (debt vs. equity). This is 'unlevered'.",
    f'={T(gref(DCF, "ebit"), "#,##0.0")}&" × (1 – "&{T(gref(DR, "p_tax"), PCT1)}&")"',
    f"={gref(DCF, 'nopat')}", MM, "DCF")
row("6.2", "Unlevered free cash flow (UFCF)",
    "NOPAT + D&A + write-offs – capex ± working capital. This is the cash the business throws off for all investors after reinvesting to grow.",
    f'={T(gref(DCF, "nopat"), "#,##0.0")}&" + "&{T(gref(DCF, "da"), "#,##0.0")}&" + "&{T(gref(DCF, "impair"), "#,##0.0")}&" – "&{T("-"+gref(DCF, "capex"), "#,##0.0")}&" + "&{T(gref(DCF, "nwc"), "#,##0.0")}',
    f"={gref(DCF, 'ufcf')}", MM, "DCF")
row("6.3", "Why stock pay is not added back",
    "Paying staff in stock is a real cost to shareholders (it dilutes them), so we leave it as an expense. Many models add it back, which makes the company look more valuable.",
    None, None, None, None)

sec("STEP 7: THE DISCOUNT RATE (WACC)")
row("7.1", "Risk-free rate",
    "What you earn with no risk: the 10-year US Treasury yield on Dec 18, 2026.",
    None, f"={wc('rf')}", PCT2, "WACC")
row("7.2", "Beta",
    "How much the stock moves vs. the whole market. 1.0 = moves with the market; 0.92 = a bit less.",
    None, f"={wc('beta')}", "0.00", "WACC")
row("7.3", "Equity risk premium",
    "The extra return investors demand for owning stocks instead of Treasuries (Damodaran's estimate).",
    None, f"={wc('erp')}", PCT2, "WACC")
row("7.4", "Cost of equity (CAPM)",
    "Risk-free rate + beta × equity risk premium. This is the return shareholders expect.",
    f'={T(wc("rf"), PCT2)}&" + "&{T(wc("beta"), "0.00")}&" × "&{T(wc("erp"), PCT2)}',
    f"={wc('ke')}", PCT2, "WACC")
row("7.5", "WACC",
    "Weighted Average Cost of Capital blends the cost of equity and of debt by how much of each the company uses. Chipotle has no debt, so WACC = cost of equity.",
    f'={T(wc("we"), "0%")}&" × "&{T(wc("ke"), PCT2)}&" + "&{T(wc("wd"), "0%")}&" × "&{T(wc("kd_at"), PCT2)}',
    f"={wc('wacc')}", PCT2, "WACC")

sec("STEP 8: SHRINK FUTURE CASH TO TODAY (discounting)")
row("8.1", "Discount factor",
    "1 ÷ (1 + WACC) ^ years from today. We use 'mid-year': cash arrives through the year, so 2027 cash is on average half a year away.",
    f'="1 ÷ (1 + "&{T(dcfc("wacc"), PCT2)}&") ^ "&{T(gref(DCF, "dp"), "0.0")}',
    f"={gref(DCF, 'df')}", "0.0000", "DCF")
row("8.2", "Present value of 2027 cash",
    "Free cash flow × discount factor.",
    f'={T(gref(DCF, "ufcf"), "#,##0.0")}&" × "&{T(gref(DCF, "df"), "0.0000")}',
    f"={gref(DCF, 'pv')}", MM, "DCF")
row("8.3", "Add up all 9 years",
    "Sum of present values for 2027E–2035E.",
    None, f"={dcfc('sum_pv')}", MM, "DCF")

sec("STEP 9: EVERYTHING AFTER 2035 (terminal value)")
row("9.1", "Why we need it",
    "Chipotle will not stop existing in 2035. We assume after that it grows forever at a slow, steady rate (3%, about the long-run growth of the economy).",
    None, f"={dcfc('g')}", PCT1, "DCF")
row("9.2", "Normalized final-year cash",
    "To grow 3% a year forever, the company has to keep reinvesting part of its profit: growth ÷ return on new investment (20%). So final cash = NOPAT × (1 + g) × (1 – g ÷ RONIC).",
    f'={T(dcfc("nopat_t"), "#,##0.0")}&" – "&{T("-"+dcfc("reinv"), "#,##0.0")}',
    f"={dcfc('fcf_t')}", MM, "DCF")
row("9.3", "Terminal value (Gordon growth)",
    "Value of a cash stream growing forever = next year's cash ÷ (WACC – growth). This is the lemonade-stand formula from 0.2 with growth added.",
    f'={T(dcfc("fcf_t"), "#,##0.0")}&" ÷ ("&{T(dcfc("wacc"), PCT2)}&" – "&{T(dcfc("g"), PCT2)}&")"',
    f"={dcfc('tv')}", MM, "DCF")
row("9.4", "Terminal value in today's money",
    "Discount it back 9 years from the end of 2035.",
    f'={T(dcfc("tv"), "#,##0.0")}&" ÷ (1 + "&{T(dcfc("wacc"), PCT2)}&") ^ 9"',
    f"={dcfc('pv_tv')}", MM, "DCF")
row("9.5", "How much of the value is 'forever'",
    "Share of total value coming from after 2035. 60-75% is normal, and it is why small changes in WACC or growth move the answer a lot.",
    None, f"={dcfc('tv_pct')}", PCT1, "DCF")

sec("STEP 10: FROM COMPANY VALUE TO SHARE PRICE")
row("10.1", "Enterprise value (EV)",
    "Value of the whole business = PV of 2027–2035 cash + PV of terminal value.",
    f'={T(dcfc("sum_pv"), "#,##0.0")}&" + "&{T(dcfc("pv_tv"), "#,##0.0")}',
    f"={dcfc('ev')}", MM, "DCF")
row("10.2", "Equity value",
    "EV + cash and investments – debt. Shareholders own the business plus its cash, minus anything owed to lenders.",
    f'={T(dcfc("ev"), "#,##0.0")}&" + "&{T(dcfc("cash"), "#,##0.0")}&" – "&{T(dcfc("debt"), "#,##0.0")}',
    f"={dcfc('eqv')}", MM, "DCF")
row("10.3", "Value per share",
    "Equity value ÷ diluted shares (shares outstanding plus stock awards that will become shares).",
    f'={T(dcfc("eqv"), "#,##0.0")}&" ÷ "&{T(dcfc("dilsh"), "#,##0.0")}',
    f"={dcfc('px')}", PS, "DCF")
row("10.4", "Compare to the market",
    "Our value ÷ today's share price – 1. Negative means the stock looks expensive on our assumptions.",
    f'={T(dcfc("px"), "$0.00")}&" ÷ "&{T(dcfc("cur"), "$0.00")}&" – 1"',
    f"={dcfc('updown')}", PCT1, "DCF")
row("10.5", "Cross-check with an exit multiple",
    "Instead of 'grows forever', assume someone buys the company in 2035 at 15x its EBITDA. Bankers show both methods because each has blind spots.",
    None, f"={dcfc('px_em')}", PS, "DCF")
row("10.6", "Sensitivity tables",
    "The answer depends heavily on WACC and growth, so the DCF sheet shows the share price for a grid of values. In an interview, quote a range, not one number.",
    None, None, None, "DCF")

sec("LIKELY INTERVIEW QUESTIONS (answers based on this model)")
qa = [
    ("Walk me through a DCF.",
     "Forecast unlevered free cash flow for 5-10 years, calculate a terminal value with either perpetuity growth or an exit multiple, discount both to today at the WACC to get enterprise value, then add cash and subtract debt to get equity value, and divide by diluted shares."),
    ("How do the three statements link?",
     "Net income flows to the top of the cash flow statement and into retained earnings. Non-cash items and working capital changes adjust it to cash from operations. Ending cash from the cash flow becomes balance sheet cash, and capex and D&A move PP&E."),
    ("If depreciation goes up by $10, what happens?",
     "Income statement: pre-tax income falls $10, tax falls $2.50 at 25%, net income falls $7.50. Cash flow: net income -7.50 plus D&A +10 = cash up $2.50. Balance sheet: cash +2.50, PP&E -10, so assets -7.50; retained earnings -7.50. It balances."),
    ("Why unlevered free cash flow?",
     "It is the cash available to all investors before any interest, so it values the whole business regardless of financing. That is why we discount at the WACC and then adjust for cash and debt."),
    ("How did you forecast revenue?",
     "Bottom-up: number of restaurants (openings minus closures, based on management guidance of 350-370 openings in 2026) times sales per restaurant, growing about 2.5% a year."),
    ("Why aren't leases treated as debt?",
     "Rent is already an operating cost inside EBIT. Subtracting lease liabilities as debt as well would count the same cost twice. You can do it the other way, but then you must add rent back to EBITDA."),
    ("What is the biggest risk in your valuation?",
     "The terminal value is about two-thirds of the total, so WACC and long-term growth drive the answer. Unit growth and margins are the main operating risks."),
    ("Is Chipotle a buy?",
     "On my base case it is worth about $32 vs. a $35.73 price, so it looks slightly overvalued. The market is pricing in faster growth or higher margins than I assume. With an exit multiple it looks undervalued, so the honest answer is roughly fairly valued."),
]
for i, (q, a) in enumerate(qa, 1):
    row(f"Q{i}", q, a, None, None, None, None)

ws = wb.create_sheet("Walkthrough", 1)
ws.sheet_view.showGridLines = False
for k, w in {"A": 6, "B": 34, "C": 78, "D": 58, "E": 14, "F": 22}.items():
    ws.column_dimensions[k].width = w
ws["A1"] = "Walkthrough: every step of the model, explained"
ws["A1"].font = font(name=SERIF, size=16, bold=True)
ws["A2"] = f"All numbers on this page are live links. Worked example year: {Y}E. Change an input on Drivers or WACC and this page updates."
ws["A2"].font = font(name=SERIF, size=11, italic=True)
hdr_r = 4
for k, t in zip("ABCDEF", ("Step", "What we are doing", "Plain-English explanation", f"The calculation ({Y}E example)", "Result", "Find it on")):
    c = ws[f"{k}{hdr_r}"]
    c.value = t
    c.font = font(name=SERIF, bold=True, size=11)
    c.alignment = Alignment(horizontal="right" if k == "E" else "left", vertical="bottom")
r = hdr_r + 1
WT_LAST = r
for kind, step, title, expl, calc, res, fmt, where in W:
    if kind == "sec":
        r += 1
        ws[f"A{r}"] = title
        ws[f"A{r}"].font = font(name=SERIF, bold=True, size=12)
        r += 1
        continue
    ws[f"A{r}"] = step
    ws[f"A{r}"].font = font(bold=True)
    ws[f"B{r}"] = title
    ws[f"B{r}"].font = font(bold=True)
    ws[f"C{r}"] = expl
    ws[f"C{r}"].font = font()
    if calc:
        put(ws, f"D{r}", calc)
    if res:
        put(ws, f"E{r}", res, fmt, bold=True)
    if where:
        ws[f"F{r}"] = where
        ws[f"F{r}"].font = font(size=9, color="595959")
    for k in "ABCDEF":
        ws[f"{k}{r}"].alignment = Alignment(wrap_text=True, vertical="top",
                                            horizontal="right" if k == "E" else "left")
    lines = max(1, len(expl or "") // 80 + 1, len(str(calc or "")) // 150 + 1)
    ws.row_dimensions[r].height = 13.5 * lines + 3
    WT_LAST = r
    r += 1
ws.freeze_panes = "A5"
WT_FIRST = hdr_r


# ===========================================================================
# Borders: thin black box around every table, light grey hairlines inside
# ===========================================================================
grey = Side(style="thin", color="BFBFBF")


def box(ws, r1, r2, c1, c2):
    for rr_ in range(r1, r2 + 1):
        for cc in range(c1, c2 + 1):
            cell = ws.cell(row=rr_, column=cc)
            old = cell.border
            keep = lambda s: s if (s is not None and s.style in ("thin", "double", "medium")) and s.color is not None and getattr(s.color, "rgb", "") in ("FF000000", "00000000") else None
            top = thin if rr_ == r1 else (keep(old.top) or grey)
            bottom = thin if rr_ == r2 else (keep(old.bottom) or grey)
            left = thin if cc == c1 else grey
            right = thin if cc == c2 else grey
            cell.border = Border(top=top, bottom=bottom, left=left, right=right)


def last_row(ws):
    return max((c.row for row_ in ws.iter_rows() for c in row_ if c.value is not None), default=1)


ncol = FIRST_COL + len(YEARS) - 1
for name in (DR, IS, BS, CF):
    s_ = wb[name]
    box(s_, 5, last_row(s_), 1, ncol)
    # heavier line between historical and projected years
    for rr_ in range(5, last_row(s_) + 1):
        c_ = s_[f"{COL[2026]}{rr_}"]
        c_.border = Border(top=c_.border.top, bottom=c_.border.bottom, right=c_.border.right, left=thin)
s_ = wb[SD]
box(s_, 5, R[SD]["_chk_last"], 1, 7)
s_ = wb[WC]
box(s_, 5, max(R[WC].values()), 1, 4)
s_ = wb[DCF]
box(s_, 5, R[DCF]["pv"], 1, ncol)
box(s_, R[DCF]["h_inp"], R[DCF]["px_em"], 1, 4)
box(s_, hr, hr + 5, 2, 7)
box(s_, hr2, hr2 + 5, 2, 7)
s_ = wb["Walkthrough"]
box(s_, WT_FIRST, WT_LAST, 1, 6)
s_ = wb["Cover"]
box(s_, 6, 6 + len(summ), 2, 3)


for s in wb.worksheets:
    s.sheet_properties.tabColor = None
    s.page_setup.orientation = "landscape"
    s.page_setup.fitToWidth = 1
    s.page_setup.fitToHeight = 0
    s.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
print("saved", OUT)
