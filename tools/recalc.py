"""Recalculate a workbook with LibreOffice and store the results in place.

openpyxl writes formulas without values. LibreOffice opens a copy, computes it, and
the computed values are written back next to each formula. Styles, notes and Excel
data tables in the original file are left alone.

Usage: python recalc.py model.xlsx [more.xlsx ...]
"""
import re, subprocess, sys, tempfile, zipfile, os, datetime
from pathlib import Path
from xml.sax.saxutils import escape
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel


def computed(path, tmp):
    subprocess.run(["soffice", "--headless", f"-env:UserInstallation=file://{tmp}/profile", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                    "--outdir", f"{tmp}/out", str(path)], check=True, capture_output=True, timeout=180)
    return load_workbook(f"{tmp}/out/{Path(path).name}", data_only=True)


def recalc(path):
    with tempfile.TemporaryDirectory() as tmp:
        vals = computed(path, tmp)
        zin = zipfile.ZipFile(path)
        rels = dict(re.findall(r'Target="([^"]+)"[^>]*?Id="([^"]+)"', zin.read("xl/_rels/workbook.xml.rels").decode()))
        rels.update({t: i for i, t in re.findall(r'Id="([^"]+)"[^>]*?Target="([^"]+)"', zin.read("xl/_rels/workbook.xml.rels").decode())})
        ids = {i: "xl/" + t.lstrip("/").removeprefix("xl/") for t, i in rels.items()}
        names = [s.title for s in load_workbook(path, read_only=True).worksheets]
        rids = re.findall(r'<sheet [^>]*?r:id="([^"]+)"', zin.read("xl/workbook.xml").decode())
        parts = {ids[r]: n for r, n in zip(rids, names)}

        def fill(sheet):
            def sub(m):
                attrs, ref, body = m.group(1), m.group(2), m.group(3)
                f = re.search(r"<f\b.*?</f>|<f\b[^>]*/>", body, re.S)
                if not f or 't="dataTable"' in f.group(0):
                    return m.group(0)
                v = sheet[ref].value
                attrs = re.sub(r'\st="[^"]*"', "", attrs)
                if v is None:
                    return f"<c{attrs}>{f.group(0)}</c>"
                if isinstance(v, bool):
                    attrs, v = attrs + ' t="b"', int(v)
                elif isinstance(v, (datetime.datetime, datetime.date)):
                    v = to_excel(v)
                elif isinstance(v, str):
                    attrs, v = attrs + (' t="e"' if v.startswith("#") else ' t="str"'), escape(v)
                return f"<c{attrs}>{f.group(0)}<v>{v}</v></c>"
            return sub

        out = f"{path}.tmp"
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in parts:
                    data = re.sub(r'<c((?:\s[a-z]+="[^"]*")*?\sr="([A-Z]+\d+)"(?:\s[a-z]+="[^"]*")*)>(.*?)</c>',
                                  fill(vals[parts[item.filename]]), data.decode(), flags=re.S).encode()
                z.writestr(item, data)
        zin.close()
        os.replace(out, path)


if __name__ == "__main__":
    for p in sys.argv[1:]:
        recalc(p)
        print("recalculated", p)
