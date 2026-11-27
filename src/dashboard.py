#!/usr/bin/env python3
"""Turn a CSV or XLSX file into one self-contained HTML dashboard. Standard library only."""
import argparse, csv, html, re, sys, zipfile
import xml.etree.ElementTree as ET
from collections import OrderedDict

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

def col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n - 1

def read_xlsx(path):
    """Read the first sheet of an .xlsx file into a list of rows (strings)."""
    with zipfile.ZipFile(path) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
        sheet = sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet"))[0]
        root = ET.fromstring(z.read(sheet))
        rows = []
        for r in root.iter("{%s}row" % NS["m"]):
            row = {}
            for c in r.findall("m:c", NS):
                v = c.find("m:v", NS)
                if c.get("t") == "inlineStr":
                    row[col_index(c.get("r"))] = "".join(t.text or "" for t in c.iter("{%s}t" % NS["m"]))
                    continue
                if v is None:
                    continue
                val = v.text or ""
                if c.get("t") == "s":
                    val = shared[int(val)]
                row[col_index(c.get("r"))] = val
            if row:
                rows.append([row.get(i, "") for i in range(max(row) + 1)])
        return rows

def read_table(path):
    if path.lower().endswith(".xlsx"):
        rows = read_xlsx(path)
    else:
        with open(path, newline="", encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
    header, body = rows[0], rows[1:]
    width = len(header)
    body = [(r + [""] * width)[:width] for r in body if any(c.strip() for c in r)]
    return header, body

def to_num(s):
    s = s.strip().replace(",", "").replace("%", "")
    try:
        return float(s)
    except ValueError:
        return None

def fmt(x):
    if abs(x) >= 1000:
        return f"{x:,.0f}"
    return f"{x:,.2f}".rstrip("0").rstrip(".")

def split_columns(header, body):
    nums, cats = [], []
    for i, h in enumerate(header):
        vals = [r[i] for r in body if r[i].strip()]
        ok = vals and sum(to_num(v) is not None for v in vals) / len(vals) >= 0.9
        (nums if ok else cats).append(i)
    return nums, cats

def bar_chart(title, pairs, color):
    w, row_h, left = 560, 26, 150
    h = row_h * len(pairs) + 40
    top = max(v for _, v in pairs) or 1
    out = [f'<svg viewBox="0 0 {w} {h}" role="img" aria-label="{html.escape(title)}">',
           f'<text x="0" y="16" class="ct">{html.escape(title)}</text>']
    for k, (name, v) in enumerate(pairs):
        y = 30 + k * row_h
        bw = max(2, (w - left - 70) * v / top)
        out.append(f'<text x="{left-8}" y="{y+15}" text-anchor="end" class="lb">{html.escape(name[:20])}</text>')
        out.append(f'<rect x="{left}" y="{y}" width="{bw:.1f}" height="18" rx="3" fill="{color}"/>')
        out.append(f'<text x="{left+bw+6:.1f}" y="{y+14}" class="lb">{fmt(v)}</text>')
    out.append("</svg>")
    return "\n".join(out)

COLORS = ["#0f766e", "#b45309", "#1d4ed8", "#be123c", "#6d28d9"]

def build(header, body, title):
    nums, cats = split_columns(header, body)
    cat = cats[0] if cats else None
    cards, charts = [], []
    for n, i in enumerate(nums):
        vals = [to_num(r[i]) for r in body if to_num(r[i]) is not None]
        cards.append(f'<div class="card"><div class="k">{html.escape(header[i])}</div>'
                     f'<div class="v">{fmt(sum(vals))}</div>'
                     f'<div class="s">avg {fmt(sum(vals)/len(vals))} &middot; max {fmt(max(vals))}</div></div>')
        if cat is not None:
            agg = OrderedDict()
            for r in body:
                v = to_num(r[i])
                if v is not None:
                    agg[r[cat]] = agg.get(r[cat], 0) + v
            pairs = sorted(agg.items(), key=lambda kv: -kv[1])[:10]
            charts.append(bar_chart(f"{header[i]} by {header[cat]} (top {len(pairs)})", pairs, COLORS[n % 5]))
    rows = "".join("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in r) + "</tr>" for r in body[:15])
    head = "".join(f"<th>{html.escape(h)}</th>" for h in header)
    return f"""<!doctype html><html lang="en"><meta charset="utf-8"><title>{html.escape(title)}</title>
<style>body{{font-family:system-ui,sans-serif;background:#f6f5f1;color:#1c1917;margin:0;padding:28px;max-width:1100px;margin:auto}}
h1{{margin:0 0 4px}}.sub{{color:#57534e;margin-bottom:20px}}.cards{{display:flex;gap:12px;flex-wrap:wrap}}
.card{{background:#fff;border-radius:10px;padding:14px 18px;min-width:170px;box-shadow:0 1px 3px #0002}}
.k{{font-size:12px;color:#57534e;text-transform:uppercase}}.v{{font-size:28px;font-weight:700}}.s{{font-size:12px;color:#78716c}}
.charts{{display:grid;grid-template-columns:repeat(auto-fit,minmax(520px,1fr));gap:16px;margin:20px 0}}
.charts svg{{background:#fff;border-radius:10px;padding:12px;box-shadow:0 1px 3px #0002}}
.ct{{font-weight:700;font-size:13px}}.lb{{font-size:12px;fill:#44403c}}
table{{border-collapse:collapse;background:#fff;width:100%;font-size:13px}}th,td{{padding:6px 10px;border-bottom:1px solid #e7e5e4;text-align:left}}th{{background:#0f766e;color:#fff}}
footer{{margin-top:18px;font-size:12px;color:#78716c}}</style>
<h1>{html.escape(title)}</h1><div class="sub">{len(body)} rows &middot; {len(header)} columns</div>
<div class="cards">{''.join(cards)}</div><div class="charts">{''.join(charts)}</div>
<h3>First rows</h3><table><tr>{head}</tr>{rows}</table>
<footer>Built with sheet-to-dashboard by Khaled Dawod</footer></html>"""

def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("input", help=".csv or .xlsx file")
    p.add_argument("--out", default="dashboard.html")
    p.add_argument("--title", default=None)
    a = p.parse_args()
    header, body = read_table(a.input)
    title = a.title or a.input.rsplit("/", 1)[-1].rsplit(".", 1)[0].replace("_", " ").title() + " dashboard"
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(build(header, body, title))
    print(f"Wrote {a.out} ({len(body)} rows)")

if __name__ == "__main__":
    sys.exit(main())
