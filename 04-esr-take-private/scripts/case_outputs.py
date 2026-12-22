"""
Recalculate the model once per case (1 = Downside, 2 = Base, 3 = Upside) and save
the key outputs to JSON for the charts and the IC memo. Reads a Data-Table-free
build so LibreOffice can evaluate every formula.

Usage: python case_outputs.py model_nodt.xlsx model_meta.json out.json
"""
import json, subprocess, sys, tempfile
from pathlib import Path
from openpyxl import load_workbook

nodt, meta_p, out = sys.argv[1:4]
meta = json.load(open(meta_p))
O, Dt, X = meta["O"], meta["Dt"], meta["X"]
tmp = Path(tempfile.mkdtemp(prefix="cases_"))
case_cell = meta["REG"]["case"].split("!")[1].replace("$", "")
for cs in (1, 2, 3):
    wb = load_workbook(nodt)
    wb["02_Assumptions"][case_cell] = cs
    wb.save(tmp / f"c{cs}.xlsx")
subprocess.run(f"ls {tmp}/c*.xlsx | xargs -P 3 -I{{}} python3 {Path(__file__).resolve().parents[2] / 'tools' / 'recalc.py'} {{}}",
               shell=True, check=True, capture_output=True)
cols = "DEFGHIJ"
res = {}
for cs, name in ((1, "Downside"), (2, "Base"), (3, "Upside")):
    wb = load_workbook(tmp / f"c{cs}.xlsx", data_only=True)
    s6, s7, s8 = wb["06_Operating_Model"], wb["07_Debt_Cash_Sweep"], wb["08_Returns_Sensitivities"]
    row = lambda ws, r: [ws[f"{c}{r}"].value for c in cols]
    res[name] = {
        "years": row(s6, 6),
        "fm_ebitda": row(s6, O["fme"]),
        "cash_ebitda": row(s6, O["ce"]),
        "fcf": row(s6, O["fcf"]),
        "fee_aum": row(s6, O["aum"]),
        "bs_inv": row(s6, O["bc"]),
        "net_debt": row(s7, Dt["nd"]),
        "lev": row(s7, Dt["lev"]),
        "icr": row(s7, Dt["icr"]),
        "liq": row(s7, Dt["liq"]),
        "cash": row(s7, Dt["ce"]),
        "moic": s8[f"C{X['moic']}"].value,
        "irr": s8[f"C{X['irr']}"].value,
        "irr_illiq": s8[f"F{X['irr']}"].value,
        "exit_eq": s8[f"C{X['eq']}"].value,
        "exit_ps": s8[f"C{X['ps']}"].value,
        "exit_mult": s8[f"C{X['mult']}"].value,
        "be_mult": s8[f"C{X['irr2'] + 1}"].value,
    }
json.dump(res, open(out, "w"), indent=1, default=str)
for k, v in res.items():
    print(k, round(v["moic"], 2), round(v["irr"], 4), round(v["exit_ps"], 2), [round(x, 1) for x in v["lev"]])
