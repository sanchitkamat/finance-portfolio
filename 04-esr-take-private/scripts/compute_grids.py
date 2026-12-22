"""
Evaluate the 08_Returns_Sensitivities Data Tables outside Excel.

Excel Data Tables (What-If) recompute natively in Excel, but LibreOffice does not
evaluate the dataTable formula type. For every grid point this script writes the
driver values into the blank override cells (E7:E12) of a copy built without
Data Tables, recalculates each copy with LibreOffice, and reads the output cell. It then writes those results into the cached values of the Data Table
cells, so previews and non-Excel readers see the same numbers Excel will compute.
The Data Table formulas themselves are left untouched.

Usage: NODT_COPY=model_nodt.xlsx python compute_grids.py model.xlsx model_meta.json
"""
import json, os, re, shutil, subprocess, sys, tempfile, zipfile
from pathlib import Path

xlsx, meta_p = sys.argv[1], sys.argv[2]
meta = json.load(open(meta_p))
G, OV = meta["GRIDS"], meta["OV"]
SHEET = "08_Returns_Sensitivities"

# corner cell holds "=<output ref>"; read it from the built workbook
from openpyxl import load_workbook  # noqa: E402
wbf = load_workbook(xlsx)
ws = wbf[SHEET]

jobs = []  # (grid, i, j, {cell: value}, out_cell)
for name, g in G.items():
    cr, cc = g["corner"]
    out_cell = ws.cell(cr, cc).value.lstrip("=").replace("$", "")
    for i, sv in enumerate(g["side"]):
        for j, tv in enumerate(g["top"]):
            jobs.append((name, i, j, {g["r2"]: sv, g["r1"]: tv}, out_cell))

# Build one copy per grid point from the Data-Table-free build (NO_DT=1), set the
# driver cells, recalculate all copies with LibreOffice in parallel, read outputs.
import subprocess as sp
nodt = os.environ["NODT_COPY"]
tmp = Path(tempfile.mkdtemp(prefix="grids_"))
for k, (name, i, j, sets, out) in enumerate(jobs):
    w = load_workbook(nodt)
    s8 = w[SHEET]
    for cell, v in sets.items():
        s8[cell] = v
    w.save(tmp / f"s{k:03d}.xlsx")
recalc = Path(__file__).resolve().parents[2] / "tools" / "recalc.py"
sp.run(f"ls {tmp}/s*.xlsx | xargs -P 4 -I{{}} python3 {recalc} {{}}", shell=True, check=True, capture_output=True)
vals = {}
for k, (name, i, j, sets, out) in enumerate(jobs):
    v = load_workbook(tmp / f"s{k:03d}.xlsx", data_only=True)[SHEET][out].value
    if v is None:
        sys.exit(f"grid point {k} not computed")
    vals[(name, i, j)] = float(v)

# results json for charts / memo
res_json = {name: [[vals[(name, i, j)] for j in range(g["cols"])] for i in range(g["rows"])] for name, g in G.items()}
json.dump({"grids": res_json, "meta": G}, open(xlsx.replace(".xlsx", "_grids.json"), "w"), indent=1)

# inject cached values into sheet XML for the Data Table body cells
from openpyxl.utils import get_column_letter as CL  # noqa: E402
cellvals = {}
for name, g in G.items():
    cr, cc = g["corner"]
    for i in range(g["rows"]):
        for j in range(g["cols"]):
            cellvals[f"{CL(cc + 1 + j)}{cr + 1 + i}"] = vals[(name, i, j)]

zin = zipfile.ZipFile(xlsx)
wbxml = zin.read("xl/workbook.xml").decode()
rels = zin.read("xl/_rels/workbook.xml.rels").decode()
rid = re.search(r'<sheet[^>]*name="%s"[^>]*r:id="(rId\d+)"' % SHEET, wbxml).group(1)
target = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or re.search(r'Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
part = "xl/" + target.group(1).lstrip("/").replace("xl/", "")
xml = zin.read(part).decode()


def fix(m):
    ref = m.group(1)
    if ref not in cellvals:
        return m.group(0)
    v = repr(cellvals[ref])
    whole = m.group(0)
    if whole.endswith("/>"):
        attrs = whole[:-2]
        attrs = re.sub(r'\st="[^"]*"', "", attrs)
        return f"{attrs}><v>{v}</v></c>"
    head, body = re.match(r"(<c [^>]*>)(.*)</c>", whole, re.S).groups()
    head = re.sub(r'\st="[^"]*"', "", head)
    body = re.sub(r"<v>.*?</v>", "", body, flags=re.S)
    return f"{head}{body}<v>{v}</v></c>"


xml2 = re.sub(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', fix, xml, flags=re.S)
out = xlsx + ".tmp"
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == part:
            data = xml2.encode()
        zout.writestr(item, data)
zin.close()
os.replace(out, xlsx)
print(json.dumps({k: [[round(x, 4) for x in row] for row in v] for k, v in res_json.items()}, indent=0))
