"""Add MSCI ACWI (Yahoo Finance) as benchmark to the USD YTD and 3Y performance slides.

usage: python3 add_acwi_benchmark.py deck_in.pptx deck_out.pptx [acwi.json]

Benchmark series: iShares MSCI ACWI ETF (Yahoo symbol ACWI), adjusted close in USD = dividends reinvested,
net of the ETF's fees. Without acwi.json the daily history is downloaded from Yahoo Finance.
On each date of the portfolio series the benchmark takes its last close on or before that date.
"""
import bisect
import copy
import datetime as dt
import json
import re
import sys

from pptx import Presentation
from pptx.chart.data import XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_LEGEND_POSITION
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

NAVY = RGBColor(0x00, 0x20, 0x60)
SYMBOL = "ACWI"
NAME = "MSCI ACWI"
MONTHS = {m: i for i, m in enumerate(["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov",
                                      "Dec"], 1)}


def fetch(start, end):
    import requests
    s = requests.Session()
    s.headers.update({"User-Agent": "Mozilla/5.0"})
    try:
        s.get("https://fc.yahoo.com", timeout=10)
    except Exception:
        pass
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb", timeout=10).text
    p1 = int(dt.datetime.combine(start - dt.timedelta(days=10), dt.time()).timestamp())
    p2 = int(dt.datetime.combine(end + dt.timedelta(days=2), dt.time()).timestamp())
    r = s.get(f"https://query2.finance.yahoo.com/v8/finance/chart/{SYMBOL}",
              params={"period1": p1, "period2": p2, "interval": "1d", "crumb": crumb}, timeout=20)
    x = r.json()["chart"]["result"][0]
    off = x["meta"].get("gmtoffset", 0)
    adj = x["indicators"]["adjclose"][0]["adjclose"]
    return [((dt.datetime.fromtimestamp(t + off, dt.timezone.utc)).date().isoformat(), None, a)
            for t, a in zip(x["timestamp"], adj) if a is not None]


def serial(d):
    return (d - dt.date(1899, 12, 30)).days


def from_serial(n):
    return dt.date(1899, 12, 30) + dt.timedelta(days=int(round(float(n))))


def pct(v):
    s = f"{abs(v) * 100:.2f}%"
    return ("+" if v >= 0 else "−") + s


def parse_date(txt, year_default):
    t = re.sub(r"\(.*?\)", "", txt).replace("Sept", "Sep").strip()
    p = t.split()
    y = int(p[2]) if len(p) > 2 else year_default
    return dt.date(y, MONTHS[p[1][:3]], int(p[0]))


def set_text(tc, txt):
    """Replace the text of a copied cell, keeping its run formatting."""
    ps = tc.findall(".//" + qn("a:p"))
    runs = ps[0].findall(qn("a:r"))
    for extra in runs[1:]:
        ps[0].remove(extra)
    for p in ps[1:]:
        p.getparent().remove(p)
    if runs:
        runs[0].find(qn("a:t")).text = txt


def process(slide, bench):
    d = [p[0] for p in bench]
    a = [p[2] for p in bench]

    def at(day):
        i = bisect.bisect_right(d, day.isoformat()) - 1
        if i < 0:
            raise ValueError(f"no benchmark price on or before {day}")
        return a[i]

    chart = next(sh for sh in slide.shapes if sh.has_chart).chart
    table_shape = next(sh for sh in slide.shapes if sh.has_table)
    ser = chart.plots[0].series[0]
    xs = [float(v.text) for v in ser._element.xpath("./c:xVal//c:pt/c:v")]
    ys = [float(v.text) for v in ser._element.xpath("./c:yVal//c:pt/c:v")]
    days = [from_serial(x) for x in xs]
    b0 = at(days[0])
    by = [at(x) / b0 - 1 for x in days]

    cd = XyChartData()
    s1 = cd.add_series(ser.name)
    for x, y in zip(xs, ys):
        s1.add_data_point(x, y)
    s2 = cd.add_series(f"{NAME} (USD, total return)")
    for x, y in zip(xs, by):
        s2.add_data_point(x, y)
    chart.replace_data(cd)
    for s in chart.plots[0].series:
        for c in s._element.xpath("./c:xVal//c:formatCode"):
            c.text = "dd\\ mmm\\ yy"
    s2 = chart.plots[0].series[1]
    s2.format.line.color.rgb = NAVY
    s2.format.line.width = Pt(1.5)
    s2.smooth = False
    from pptx.enum.chart import XL_MARKER_STYLE
    s2.marker.style = XL_MARKER_STYLE.NONE
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.include_in_layout = False
    chart.legend.font.size = Pt(8)
    lo = min(min(ys), min(by))
    hi = max(max(ys), max(by))
    # both axes of an XY chart are c:valAx: set the scale on the vertical one (axPos = l) only
    C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    step = 0.02 if hi - lo < 0.25 else 0.10
    import math
    for ax in chart._chartSpace.iter(C + "valAx"):
        if ax.find(C + "axPos").get("val") != "l":
            continue
        sc = ax.find(C + "scaling")
        for tag, v in (("max", math.ceil(hi / step) * step), ("min", math.floor(lo / step) * step)):
            el = sc.find(C + tag)
            if el is None:
                from lxml import etree
                el = etree.SubElement(sc, C + tag)
            el.set("val", f"{v:.4f}")
        mu = ax.find(C + "majorUnit")
        if mu is not None:
            mu.set("val", str(step))
    for i, sr in enumerate(chart.plots[0].series):
        sr.smooth = False
        for u in sr._element.iter("{http://schemas.microsoft.com/office/drawing/2014/chart}uniqueId"):
            u.set("val", "{%08d-B17C-4FF1-B84A-F9D434A3771D}" % i)

    # table: insert benchmark columns after the period-return and the cumulative columns
    tbl = table_shape.table
    rows = list(tbl.rows)
    year = days[-1].year
    ends = [parse_date(r.cells[0].text, year) for r in rows[1:]]
    starts = [days[0]] + ends[:-1]
    per = [at(e) / at(s) - 1 for s, e in zip(starts, ends)]
    cum = [at(e) / b0 - 1 for e in ends]
    head_per = rows[0].cells[1].text
    head_cum = rows[0].cells[2].text
    for r_i, row in enumerate(rows):
        tr = row._tr
        tcs = tr.findall(qn("a:tc"))
        new1 = copy.deepcopy(tcs[1])
        new2 = copy.deepcopy(tcs[2])
        if r_i == 0:
            set_text(tcs[1], f"{head_per.replace(' return', '')} ADV")
            set_text(new1, f"{head_per.replace(' return', '')} ACWI")
            set_text(tcs[2], f"{head_cum} ADV")
            set_text(new2, f"{head_cum} ACWI")
        else:
            set_text(new1, pct(per[r_i - 1]))
            set_text(new2, pct(cum[r_i - 1]))
        tcs[1].addnext(new1)
        tcs[2].addnext(new2)
    grid = tbl._tbl.find(qn("a:tblGrid"))
    gcs = grid.findall(qn("a:gridCol"))
    total = sum(int(g.get("w")) for g in gcs)
    widths = [0.28, 0.17, 0.17, 0.19, 0.19]
    grid.insert(list(grid).index(gcs[1]) + 1, copy.deepcopy(gcs[1]))
    grid.insert(list(grid).index(gcs[2]) + 1, copy.deepcopy(gcs[2]))
    for g, w in zip(grid.findall(qn("a:gridCol")), widths):
        g.set("w", str(int(total * w)))
    for row in tbl.rows:
        for c in row.cells:
            for p in c.text_frame.paragraphs:
                for r in p.runs:
                    sz = r.font.size.pt if r.font.size else 12
                    r.font.size = Pt(min(sz, 9))
    # benchmark cells in navy-on-white rows keep the copied style; colour the ACWI figures navy
    for r_i, row in enumerate(rows[1:-1], 1):
        for j in (2, 4):
            for p in row.cells[j].text_frame.paragraphs:
                for r in p.runs:
                    r.font.color.rgb = NAVY

    # footnote
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith(("Month-end", "Quarter-end")):
            p = sh.text_frame.paragraphs[-1]
            r = p.runs[-1]
            r.text = r.text.rstrip() + (f" Benchmark: {NAME}, iShares MSCI ACWI ETF adjusted close in USD "
                                        f"(dividends reinvested, net of ETF fees); source: Yahoo Finance.")
            sh.height = Inches(0.32)
    return {"bench_last": by[-1], "per": per, "cum": cum, "start": days[0], "end": days[-1]}


def main(src, dst, cache=None):
    prs = Presentation(src)
    targets = [s for s in prs.slides if s.shapes.title is not None
               and s.shapes.title.text.startswith("ADV MOPO USD Balanced")
               and any(sh.has_chart for sh in s.shapes) and any(sh.has_table for sh in s.shapes)]
    bench = json.load(open(cache)) if cache else fetch(dt.date(2023, 12, 1), dt.date.today())
    out = {}
    for s in targets:
        out[s.shapes.title.text] = process(s, bench)
    prs.save(dst)
    return out


if __name__ == "__main__":
    res = main(*sys.argv[1:4])
    for k, v in res.items():
        print(k, v["start"], v["end"], f"{v['bench_last']:+.2%}")
