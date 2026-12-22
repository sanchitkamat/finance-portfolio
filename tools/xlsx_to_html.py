"""Render a recalculated workbook as a static browser page: every tab, click a cell to see its formula.
Usage: python xlsx_to_html.py model.xlsx out.html "Title" "intro html" "download file" """
import sys, html, re, datetime
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

src, out, title, intro, download = sys.argv[1:6]
wf = load_workbook(src); wv = load_workbook(src, data_only=True)


def fmt(v, nf):
    if v is None: return ""
    if isinstance(v, bool): return str(v).upper()
    if isinstance(v, (datetime.date, datetime.datetime)): return v.strftime("%d %b %Y")
    if not isinstance(v, (int, float)): return str(v)
    nf = re.sub(r"_.", "", nf or "General")
    sec = nf.split(";")
    if v == 0 and len(sec) >= 3: return sec[2].replace('"', "")
    base = sec[1] if (v < 0 and len(sec) >= 2) else sec[0]
    neg_paren = v < 0 and len(sec) >= 2 and "(" in sec[1]
    x = abs(v) if (v < 0 and len(sec) >= 2) else v
    pctf = "%" in base
    if pctf: x *= 100
    m = re.search(r"0\.(0+)", base); dp = len(m.group(1)) if m else 0
    if base == "General":
        s = f"{x:,.4f}".rstrip("0").rstrip(".") if isinstance(x, float) else f"{x}"
        return f"{int(x)}" if abs(x) >= 1e5 and float(x).is_integer() else s
    s = f"{x:,.{dp}f}" if "," in base else f"{x:.{dp}f}"
    if "$" in base: s = "$" + s
    if pctf: s += "%"
    if re.search(r'x"?\)?$', base): s += "x"
    return f"({s})" if neg_paren else s


def hexc(c):
    r = getattr(c, "rgb", None)
    return "#" + r[-6:].upper() if isinstance(r, str) and len(r) >= 6 else None


def edge(side, name):
    if not side or not side.style: return None
    col = hexc(side.color) or "#000000"
    return f"border-{name}:" + (f"3px double {col}" if side.style == "double" else f"1px solid {col}")


classes = {}


def cls(style):
    if not style: return ""
    return ' class="' + classes.setdefault(style, f"s{len(classes)}") + '"'


panes, tabs = [], []
for i, ws in enumerate(wf.worksheets):
    vs = wv[ws.title]
    maxr = max((c.row for row in ws.iter_rows() for c in row if c.value is not None), default=1)
    maxc = min(max((c.column for row in ws.iter_rows() for c in row if c.value is not None), default=1), 30)
    merged, skip = {}, set()
    for mr in ws.merged_cells.ranges:
        merged[(mr.min_row, mr.min_col)] = (mr.max_row - mr.min_row + 1, mr.max_col - mr.min_col + 1)
        skip |= {(r, c) for r in range(mr.min_row, mr.max_row + 1) for c in range(mr.min_col, mr.max_col + 1)} - {(mr.min_row, mr.min_col)}
    widths = [int((ws.column_dimensions[get_column_letter(c)].width or 9) * 7 + 5) for c in range(1, maxc + 1)]
    rows = []
    for r in range(1, maxr + 1):
        tds = [f'<th class="rn">{r}</th>']
        spill = {}  # column -> True where text from the left runs over this empty cell
        for c in range(1, maxc + 1):
            if (r, c) in skip: continue
            cf, val, st = ws.cell(r, c), vs.cell(r, c).value, []
            f = cf.font
            col = hexc(f.color) if f.color else None
            if col and col != "#000000": st.append(f"color:{col}")
            if f.name == "Times New Roman": st.append("font-family:'Times New Roman',Times,serif")
            if f.sz and f.sz >= 11: st.append(f"font-size:{round(f.sz * 1.25)}px")
            if f.b: st.append("font-weight:700")
            if f.i: st.append("font-style:italic")
            if cf.fill and cf.fill.fill_type == "solid":
                bg = hexc(cf.fill.fgColor)
                if bg and bg != "#FFFFFF": st.append(f"background:{bg}")
            hide = set()
            if spill.get(c): hide.add("left")
            if spill.get(c + 1): hide.add("right")
            if isinstance(val, str) and not cf.alignment.wrap_text and (r, c) not in merged and cf.alignment.horizontal in (None, "left", "general"):
                need, k = len(val) * (f.sz or 10) * .66 + 12 - widths[c - 1], c + 1
                while need > 0 and k <= maxc and vs.cell(r, k).value is None and (r, k) not in skip:
                    spill[k] = True; hide.add("right"); need -= widths[k - 1]; k += 1
                if need > 0 and k <= maxc: st.append("overflow:hidden;text-overflow:ellipsis")
            st += [e for e in (edge(getattr(cf.border, n), n) for n in ("top", "bottom", "left", "right") if n not in hide) if e]
            num = isinstance(val, (int, float)) and not isinstance(val, bool)
            al = cf.alignment
            if num or isinstance(val, datetime.date) or al.horizontal == "right": st.append("text-align:right")
            elif al.horizontal == "center": st.append("text-align:center")
            if al.wrap_text: st.append("white-space:normal")
            fv = cf.value
            attr = ""
            if isinstance(fv, str) and fv.startswith("="): attr = f' data-f="{html.escape(fv)}"'
            elif type(fv).__name__ == "DataTableFormula": attr = ' data-f="Excel data table: recalculates in Excel"'
            if (r, c) in merged:
                rs, cs = merged[(r, c)]
                attr += (f' colspan="{cs}"' if cs > 1 else "") + (f' rowspan="{rs}"' if rs > 1 else "")
            text = html.escape(fmt(val, cf.number_format))
            if text.startswith("https://"): text = f'<a href="{text}">{text}</a>'
            tds.append(f"<td{cls(';'.join(st))}{attr}>{text}</td>")
        rows.append("<tr>" + "".join(tds) + "</tr>")
    head = '<tr><th class="rn"></th>' + "".join(f"<th>{get_column_letter(c + 1)}</th>" for c in range(maxc)) + "</tr>"
    cg = '<col style="width:34px">' + "".join(f'<col style="width:{w}px">' for w in widths)
    name = html.escape(ws.title)
    panes.append(f'<section class="pane" data-i="{i}" data-name="{name}" hidden><table class="g" style="width:{34 + sum(widths)}px"><colgroup>{cg}</colgroup><thead>{head}</thead><tbody>{"".join(rows)}</tbody></table></section>')
    label = re.sub(r"^\d\d_", "", ws.title).replace("_", " ")
    tabs.append(f'<button class="tab" role="tab" data-i="{i}">{html.escape(label)}</button>')

yellow = '<span><i class="chip" style="background:#FFF2CC"></i>Yellow: not disclosed in the filings</span>' if any(
    hexc(c.fill.fgColor) == "#FFF2CC" for ws in wf for row in ws.iter_rows() for c in row if c.fill and c.fill.fill_type == "solid") else ""
JS = """const tabs=[...document.querySelectorAll('.tab')],panes=[...document.querySelectorAll('.pane')];
function show(i){tabs.forEach(t=>t.setAttribute('aria-selected',t.dataset.i==i));panes.forEach(p=>p.hidden=p.dataset.i!=i);history.replaceState(null,'','#'+panes[i].dataset.name);}
tabs.forEach(t=>t.onclick=()=>show(+t.dataset.i));
const h=decodeURIComponent(location.hash.slice(1)),k=panes.findIndex(p=>p.dataset.name===h);show(k<0?0:k);
let sel=null;
document.querySelector('.wrap').addEventListener('click',e=>{const td=e.target.closest('td');if(!td)return;
 if(sel)sel.classList.remove('sel');sel=td;td.classList.add('sel');
 let n=1;for(const x of td.parentElement.children){if(x===td)break;if(x.tagName==='TD')n+=x.colSpan;}
 let c='';while(n>0){c=String.fromCharCode(65+(n-1)%26)+c;n=Math.floor((n-1)/26);}
 document.getElementById('addr').textContent=td.closest('.pane').dataset.name+'!'+c+td.parentElement.querySelector('th').textContent;
 document.getElementById('form').textContent=td.dataset.f||td.textContent||'(empty)';});"""
css = "".join(f".g .{k}{{{s}}}" for s, k in classes.items())
open(out, "w").write(f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title><link rel="stylesheet" href="../assets/site.css"><style>{css}</style></head><body class="wide">
<nav class="top"><a href="../">Finance portfolio</a><a href="{html.escape(download)}" download>Download the Excel file</a></nav>
<header><h1>{html.escape(title)}</h1>{intro}
<p class="legend"><span style="color:#0000ff">Blue: typed-in input</span><span style="color:#000">Black: formula</span><span style="color:#008000">Green: link from another tab</span>{yellow}</p></header>
<div class="bar"><div class="tabs" role="tablist">{"".join(tabs)}</div>
<div class="fx"><b id="addr">Formula</b><span id="form">Click any number to see how it is calculated</span></div></div>
<div class="wrap">{"".join(panes)}</div>
<script>{JS}</script></body></html>
""")
print("html", out)
