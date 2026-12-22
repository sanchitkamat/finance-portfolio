"""
Three 300 dpi PNG charts for the IC memo. All values are read from the
recalculated model (data_only) and the case / grid JSON written by the pipeline,
so the charts tie to the workbook.

Usage: python build_charts.py model_recalc.xlsx meta.json grids.json cases.json outdir
Fonts: Times New Roman for titles, Arial for axes; where the Microsoft fonts are
not installed, the metric-compatible Liberation Serif / Liberation Sans are used.
"""
import json, sys
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm
from openpyxl import load_workbook

xlsx, meta_p, grids_p, cases_p, outdir = sys.argv[1:6]
meta = json.load(open(meta_p)); GR = json.load(open(grids_p)); CS = json.load(open(cases_p))
wb = load_workbook(xlsx, data_only=True)

NAVY, SLATE, GREY, BURG = "#1B365D", "#4A6572", "#8C9AA6", "#8B2635"
LIGHT = "#D5DBE0"
names = {f.name for f in font_manager.fontManager.ttflist}
SERIF = "Times New Roman" if "Times New Roman" in names else "Liberation Serif"
SANS = "Arial" if "Arial" in names else "Liberation Sans"
plt.rcParams.update({"font.family": SANS, "font.size": 8.5, "axes.edgecolor": "#808080", "axes.linewidth": 0.6,
                     "xtick.color": "#404040", "ytick.color": "#404040", "axes.labelcolor": "#404040",
                     "figure.facecolor": "white", "text.parse_math": False, "axes.facecolor": "white", "savefig.facecolor": "white"})
FOOT = "Source: HKEXnews (1821); SFC Takeovers Code."


def style(ax, grid_axis="y"):
    for s in ("top", "right"):
        ax.spines[s].set_visible(False)
    ax.grid(axis=grid_axis, color="#E0E0E0", linewidth=0.6)
    ax.set_axisbelow(True)
    ax.tick_params(labelsize=8, length=2)


def ttl(fig, text, sub):
    fig.text(0.012, 0.975, text, family=SERIF, size=12.5, weight="bold", color=NAVY, va="top")
    fig.text(0.012, 0.925, sub, family=SANS, size=8, color=SLATE, va="top")


def foot(fig, extra=""):
    fig.text(0.012, 0.015, FOOT + (" " + extra if extra else ""), family=SANS, size=7, color="#606060", va="bottom")


def cell(sheet, ref):
    return wb[sheet][ref].value


# ---------------------------------------------------------------- Chart 1
s4 = wb["04_SOTP"]
ff0, ff1 = meta["SOTP_ROWS"]
rows = [(s4[f"B{r}"].value, s4[f"C{r}"].value, s4[f"D{r}"].value, s4[f"E{r}"].value) for r in range(ff0, ff1 + 1)]
REG = meta["REG"]
def regval(k):
    sh, c = REG[k].split("!")
    return wb[sh.strip("'")][c.replace("$", "")].value
offer, undist, mid = regval("price"), regval("p_undist"), regval("sotp_mid")
fig, ax = plt.subplots(figsize=(7.2, 3.6), dpi=300)
fig.subplots_adjust(left=0.36, right=0.96, top=0.80, bottom=0.17)
labels = [f"{r[0]}\n({r[3].replace('This tab', 'model tab 04')})" for r in rows][::-1]
for i, (lab, lo, hi, s) in enumerate(rows[::-1]):
    col = NAVY if lab.startswith("SOTP") else SLATE
    ax.barh(i, hi - lo, left=lo, height=0.5, color=col, edgecolor="white", linewidth=0.8)
    ax.text(lo - 0.08, i, f"{lo:.2f}", ha="right", va="center", size=7.5, color="#202020")
    ax.text(hi + 0.08, i, f"{hi:.2f}", ha="left", va="center", size=7.5, color="#202020", bbox=dict(fc="white", ec="none", pad=0.8), zorder=5)
    if lab.startswith("SOTP"):
        ax.plot([mid, mid], [i - 0.25, i + 0.25], color="white", lw=1.4)
        ax.text(mid + 0.04, i - 0.34, f"mid {mid:.2f}", ha="left", va="top", size=6.8, color=NAVY)
ax.set_yticks(range(len(rows))); ax.set_yticklabels(labels, size=7.5)
ax.axvline(offer, color=NAVY, lw=1.2); ax.axvline(undist, color=GREY, lw=1.0, ls=(0, (4, 3)))
ymax = len(rows) - 0.4
ax.text(offer + 0.08, ymax, f"Offer HK${offer:.2f}", ha="left", va="bottom", size=7.5, color=NAVY, weight="bold")
ax.text(undist - 0.08, ymax, f"Undisturbed HK${undist:.2f}\n(10 May 2024)", ha="right", va="bottom", size=7, color="#505050")
ax.set_xlim(4.5, 15.0); ax.set_ylim(-0.6, len(rows) + 0.2)
ax.set_xlabel("HK$ per share", size=8)
style(ax, "x")
ttl(fig, "ESR valuation football field vs HK$13.00 Cancellation Price", "HK$ per share. SOTP on FY24 balance sheet; FM EBITDA at IFA comps min / median / average EV/EBITDA.")
foot(fig, "SOTP haircuts are analyst inputs (model tab 04).")
fig.savefig(f"{outdir}/chart1_football_field.png", dpi=300)
plt.close(fig)

# ---------------------------------------------------------------- Chart 2
s5 = wb["05_Sources_Uses"]
U0, U1, UT = meta["SU_ROWS"]
uses = {s5[f"B{r}"].value: s5[f"C{r}"].value or 0 for r in range(U0, U1 + 1) if s5[f"B{r}"].value}
srcs = {s5[f"E{r}"].value: s5[f"F{r}"].value or 0 for r in range(U0, U1 + 1) if s5[f"E{r}"].value}
g = lambda d, keys: sum(v for k, v in d.items() if any(k.startswith(x) for x in keys))
U = [("Cash to holders", g(uses, ["Cash Alternative", "Option Offers"]), NAVY, None),
     ("Rolled shares", g(uses, ["Share Alternative"]), SLATE, None),
     ("OpCo debt", g(uses, ["Existing OpCo"]), GREY, None),
     ("Perps + NCI", g(uses, ["Perpetual", "Non-controlling"]), LIGHT, None),
     ("Fees + retained cash", g(uses, ["Transaction", "Cash retained"]), "#FFFFFF", None)]
S = [("New money", g(srcs, ["New money"]), NAVY, None),
     ("Offer Facility", g(srcs, ["Offer Facility"]), NAVY, "////"),
     ("Rollover", g(srcs, ["Rollover"]), SLATE, None),
     ("OpCo debt", g(srcs, ["Existing OpCo", "New OpCo"]), GREY, None),
     ("Perps + NCI", g(srcs, ["Perpetual", "Non-controlling"]), LIGHT, None)]
fig, (a1, a2) = plt.subplots(1, 2, figsize=(7.2, 3.9), dpi=300, gridspec_kw={"width_ratios": [1, 1.35]})
fig.subplots_adjust(left=0.09, right=0.98, top=0.80, bottom=0.19, wspace=0.30)
tot_h = max(sum(v for _, v, _, _ in U), sum(v for _, v, _, _ in S))
for x, stack in ((0, U), (1, S)):
    bottom = 0
    for lab, v, colr, hatch in stack:
        if v <= 0.05:
            continue
        a1.bar(x, v, bottom=bottom, width=0.78, color=colr, hatch=hatch, edgecolor="white", linewidth=1.0)
        if hatch:
            a1.bar(x, v, bottom=bottom, width=0.78, color="none", hatch=hatch, edgecolor="#E8ECF0", linewidth=0)
        dark = colr in (NAVY, SLATE)
        if v / tot_h > 0.07:
            a1.text(x, bottom + v / 2, f"{lab}{' ' if v / tot_h < 0.08 else chr(10)}{v:,.0f}", ha="center", va="center", size=6.6,
                    color="white" if dark else "#202020", bbox=dict(fc=colr, ec="none", pad=0.6) if hatch else None)
        else:
            a1.annotate(f"{lab.split(chr(10))[0]} {v:,.0f}", (x + 0.31, bottom + v / 2), xytext=(x + 0.36, bottom + v / 2),
                        ha="left", va="center", size=6.4, color="#202020")
        bottom += v
    a1.text(x, bottom + 150, f"{bottom:,.0f}", ha="center", va="bottom", size=7.5, weight="bold", color="#202020")
a1.set_xticks([0, 1]); a1.set_xticklabels(["Uses", "Sources"], size=8); a1.set_xlim(-0.5, 1.5)
a1.set_ylabel("US$m", size=8); a1.set_ylim(0, bottom * 1.08)
style(a1)
a1.set_title("Sources and uses at close", family=SERIF, size=10, color=NAVY, loc="left")
# Bridge: equity value to EV (SD p.13) and pro forma net debt
eqv = regval("eqv"); ev = regval("ev")
P_items = [("Equity\n@13.00", eqv)]
r0 = None
for r in range(1, s5.max_row + 1):
    if s5[f"B{r}"].value == "Add: borrowings incl. held-for-sale":
        r0 = r
P_items += [("Debt", s5[f"C{r0}"].value), ("Perps", s5[f"C{r0+1}"].value), ("NCI", s5[f"C{r0+2}"].value), ("Cash", s5[f"C{r0+3}"].value)]
cum = 0
for i, (lab, v) in enumerate(P_items):
    if i == 0:
        a2.bar(i, v, color=NAVY, width=0.6); cum = v; top = v
    else:
        colr = GREY if v >= 0 else BURG
        a2.bar(i, abs(v), bottom=cum if v >= 0 else cum + v, color=colr, width=0.6)
        if i < len(P_items):
            pass
        cum += v; top = max(cum, cum - v)
    a2.text(i, (cum if v >= 0 else cum - v) + 120, f"{v:,.0f}", ha="center", va="bottom", size=7)
a2.bar(len(P_items), ev, color=SLATE, width=0.6)
a2.text(len(P_items), ev + 120, f"{ev:,.0f}", ha="center", va="bottom", size=7.5, weight="bold")
for i in range(len(P_items)):
    lvl = sum(v for _, v in P_items[: i + 1])
    a2.plot([i + 0.3, i + 0.7], [lvl, lvl], color="#A0A0A0", lw=0.6)
a2.set_xticks(range(len(P_items) + 1))
a2.set_xticklabels([p[0] for p in P_items] + ["EV"], size=6.5)
a2.set_ylim(0, ev * 1.12); a2.set_ylabel("US$m", size=8)
style(a2)
fme = cell("03_Hist_FS", REG["fmebitda_F"].split("!")[1].replace("$", ""))
a2.set_title(f"Capitalisation bridge: EV {ev/fme:.1f}x FY24 FM EBITDA", family=SERIF, size=10, color=NAVY, loc="left")
ttl(fig, "Funding structure and pro forma capitalisation", "US$m at the deal-agreed HK$7.80/US$. Hatched = US$1.5bn certain-funds Offer Facility (drawn per SD App. V).")
foot(fig, "EV bridge per Scheme Document p.13.")
fig.savefig(f"{outdir}/chart2_sources_uses_bridge.png", dpi=300)
plt.close(fig)

# ---------------------------------------------------------------- Chart 3
fig, (b1, b2) = plt.subplots(1, 2, figsize=(7.2, 3.9), dpi=300, gridspec_kw={"width_ratios": [1, 1.25]})
fig.subplots_adjust(left=0.08, right=0.97, top=0.80, bottom=0.19, wspace=0.32)
yrs = ["PF"] + [f"FY{str(y)[2:]}" for y in CS["Base"]["years"][1:6]]
for nm, colr, ls in (("Downside", BURG, "-"), ("Base", NAVY, "-"), ("Upside", SLATE, "-")):
    lev = CS[nm]["lev"][:6]  # close to the FY29 exit
    b1.plot(range(len(lev)), lev, color=colr, lw=2, marker="o", ms=3.5, markeredgecolor="white", markeredgewidth=0.6)
    b1.text(len(lev) - 1 + 0.15, lev[-1], f"{nm} {lev[-1]:.1f}x", va="center", size=7, color=colr)
b1.text(-0.2, CS["Base"]["lev"][0], f"{CS['Base']['lev'][0]:.1f}x", ha="right", va="center", size=7, color=NAVY)
b1.set_xticks(range(len(yrs))); b1.set_xticklabels(["Close"] + [f"'{y[2:]}" for y in yrs[1:]], size=7.5); b1.set_xlabel("Financial year end", size=8)
b1.set_xlim(-1.3, len(yrs) + 1.7)
b1.set_ylabel("Net debt / FM EBITDA (x)", size=8)
style(b1)
b1.set_title("Deleveraging by case", family=SERIF, size=10, color=NAVY, loc="left")
g1 = GR["grids"]["g1"]; gm = GR["meta"]["g1"]
import numpy as np
Z = np.array(g1) * 100
cmap = LinearSegmentedColormap.from_list("bn", [BURG, "#F7F4F4", "#F4F6F8", NAVY])
vmax = max(abs(Z.min()), abs(Z.max()))
im = b2.imshow(Z, cmap=cmap, norm=TwoSlopeNorm(vmin=-vmax, vcenter=0, vmax=vmax * 0.8), aspect="auto")
for i in range(Z.shape[0]):
    for j in range(Z.shape[1]):
        v = Z[i, j]
        b2.text(j, i, f"{round(v, 1) + 0:.1f}%", ha="center", va="center", size=6.4, color="white" if abs(v) > vmax * 0.62 else "#202020")
b2.set_xticks(range(len(gm["top"]))); b2.set_xticklabels([f"{x:.0f}x" for x in gm["top"]], size=7.5)
b2.set_yticks(range(len(gm["side"]))); b2.set_yticklabels([f"{x:.2f}" for x in gm["side"]], size=7.5)
b2.set_xlabel("Exit EV / FM EBITDA", size=8); b2.set_ylabel("Entry price (HK$/share)", size=8)
b2.tick_params(length=0)
for s in b2.spines.values():
    s.set_visible(False)
bi = gm["side"].index(13.0)
b2.add_patch(plt.Rectangle((-0.5, bi - 0.5), len(gm["top"]), 1, fill=False, edgecolor="#202020", lw=0.8))
b2.set_title("Consortium IRR, FY29 exit, base case", family=SERIF, size=10, color=NAVY, loc="left")
ttl(fig, "Leverage path and consortium return sensitivity", "Net debt includes OpCo borrowings, HoldCo term loan and RCF, less cash. IRR by Excel XIRR from 30 Jun 2025.")
foot(fig, "Projections are analyst cases (model tabs 02, 06-08).")
fig.savefig(f"{outdir}/chart3_deleveraging_irr_heatmap.png", dpi=300)
plt.close(fig)
print("charts written; fonts:", SERIF, SANS)
