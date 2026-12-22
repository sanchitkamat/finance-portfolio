"""Formula audit. Usage: python formula_audit.py model.xlsx meta.json"""
import re, sys
from openpyxl import load_workbook
f = sys.argv[1]
wf = load_workbook(f); wv = load_workbook(f, data_only=True)
BLUE = "0000FF"; GREEN = "008000"
tot = dict(formulas=0, inputs=0, xsheet=0, xsheet_not_green=0, hard_outputs=0, verify=0, dt=0)
issues = []
print(f"{'Sheet':<26}{'Formulas':>9}{'Inputs':>8}{'X-sheet':>8}{'Hardcoded non-input':>21}")
for ws in wf.worksheets:
    n = dict(f=0, i=0, x=0, h=0)
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            col = (c.font.color.rgb[-6:] if c.font and c.font.color and isinstance(c.font.color.rgb, str) else None)
            if isinstance(v, str) and v.startswith(("[ASSUMPTION", "[ROUNDED", "[NOT IN FILINGS")): tot["verify"] += 1
            if isinstance(v, str) and v.startswith("="):
                n["f"] += 1
                if "!" in v and not re.search(r"^=[A-Z0-9$:]+$", v):
                    n["x"] += 1
                    if col != GREEN and re.match(r"^='?[^=+*/(]+'?![$A-Z0-9]+$", v):
                        tot["xsheet_not_green"] += 1; issues.append(f"{ws.title}!{c.coordinate} pure link not green")
            elif type(v).__name__ == "DataTableFormula":
                tot["dt"] += 1
            elif isinstance(v, (int, float)) and not isinstance(v, bool):
                if col == BLUE: n["i"] += 1
                elif ws.title not in ("08_Returns_Sensitivities",) and not (ws.title == "01_Cover" and v == 1234.5):
                    n["h"] += 1; issues.append(f"{ws.title}!{c.coordinate} number {v} not blue")
    tot["formulas"] += n["f"]; tot["inputs"] += n["i"]; tot["xsheet"] += n["x"]; tot["hard_outputs"] += n["h"]
    print(f"{ws.title:<26}{n['f']:>9}{n['i']:>8}{n['x']:>8}{n['h']:>21}")
errs = [f"{ws.title}!{c.coordinate}" for ws in wv.worksheets for r in ws.iter_rows() for c in r
        if isinstance(c.value, str) and c.value.startswith("#") and c.value.rstrip("!?/0").upper() in ("#REF", "#DIV", "#VALUE", "#NAME", "#N/A", "#NUM", "#NULL")]
ck = wv["10_Checks"]
st = [c.value for r in ck.iter_rows() for c in r if c.value in ("OK", "ERR")]
print("-" * 72)
print(f"Total formulas {tot['formulas']}, blue inputs {tot['inputs']}, cross-sheet formulas {tot['xsheet']}, data tables {tot['dt']}")
print(f"Formula errors after recalc: {len(errs)}")
print(f"10_Checks: {st.count('OK')} OK, {st.count('ERR')} ERR")
print(f"Numbers not marked as inputs (hardcoded outputs): {tot['hard_outputs']}")
print(f"Pure cross-sheet links not green: {tot['xsheet_not_green']}")
print(f"flagged inputs: {tot['verify']}")
for i in issues[:40]: print("  ", i)
