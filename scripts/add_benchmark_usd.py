"""Add MSCI ACWI (Yahoo Finance) as benchmark on the USD Balanced 3-year performance slide.

usage: python3 add_benchmark_usd.py deck_in.pptx deck_out.pptx [end YYYY-MM-DD]

Benchmark: iShares MSCI ACWI ETF (ticker ACWI, USD), adjusted close = total return with dividends
reinvested, net of the ETF's fees. The MSCI ACWI index series on Yahoo (^892400-USD-STRD) is price only.
On the slide:
  * the chart gets a second series, MSCI ACWI rebased to 100 at the start, on the same month-ends;
  * the KPI boxes are replaced by a table: YTD, 3Y cumulative, 3Y annualised, MOPO vs MSCI ACWI;
  * subtitle and footnote state the benchmark and its source.
The MOPO row keeps its [Bloomberg] placeholders (and its chart series stays empty) until refreshed.
"""
import datetime as dt
import sys

import requests
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from build_pptx import FONT, GREY, NAVY, ORANGE, rgb, set_cell, table, text

SYMBOL = "ACWI"
BENCH = "MSCI ACWI"


def month_ends(end, n=37):
    out, y, m = [], end.year, end.month
    for _ in range(n):
        nxt = dt.date(y + (m == 12), m % 12 + 1, 1)
        out.append(nxt - dt.timedelta(days=1))
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    return list(reversed(out))


def yahoo_daily(sym, start, end):
    s = requests.Session()
    s.headers.update({"User-Agent": "Mozilla/5.0"})
    try:
        s.get("https://fc.yahoo.com", timeout=10)
    except requests.RequestException:
        pass
    crumb = s.get("https://query2.finance.yahoo.com/v1/test/getcrumb", timeout=10).text
    r = s.get(f"https://query2.finance.yahoo.com/v8/finance/chart/{sym}",
              params={"period1": int(dt.datetime.combine(start, dt.time()).timestamp()),
                      "period2": int(dt.datetime.combine(end + dt.timedelta(days=3), dt.time()).timestamp()),
                      "interval": "1d", "events": "div", "crumb": crumb}, timeout=20)
    r.raise_for_status()
    x = r.json()["chart"]["result"][0]
    ts = x["timestamp"]
    adj = x["indicators"]["adjclose"][0]["adjclose"]
    return [(dt.datetime.fromtimestamp(t, dt.timezone.utc).date(), a) for t, a in zip(ts, adj) if a is not None]


def at(pts, day):
    c = [a for d, a in pts if d <= day]
    return c[-1]


def find_usd_slide(prs):
    for s in prs.slides:
        if s.shapes.title is not None and s.shapes.title.text.startswith("ADV MOPO USD Balanced"):
            return s
    raise SystemExit("USD Balanced performance slide not found")


def main(deck_in, deck_out, end):
    dates = month_ends(end)
    ytd0 = dt.date(end.year - 1, 12, 31)
    pts = yahoo_daily(SYMBOL, dates[0] - dt.timedelta(days=10), end)
    lv = [at(pts, d) for d in dates]
    bench = [100 * v / lv[0] for v in lv]
    r3 = lv[-1] / lv[0] - 1
    ra = (1 + r3) ** (1 / 3) - 1
    rytd = lv[-1] / at(pts, ytd0) - 1
    print(f"{BENCH} ({SYMBOL}) {dates[0]} -> {dates[-1]}: 3Y {r3:+.2%}, p.a. {ra:+.2%}, YTD from {ytd0}: {rytd:+.2%}")

    prs = Presentation(deck_in)
    s = find_usd_slide(prs)
    # 1. subtitle
    for ph in s.placeholders:
        if ph.placeholder_format.idx == 14:
            ph.text_frame.paragraphs[0].runs[0].text = (
                f"Simulated USD return of the current Balanced weights vs {BENCH} · "
                f"{dates[0]:%d.%m.%Y} – {dates[-1]:%d.%m.%Y} · Bloomberg, Yahoo Finance")
    # 2. chart: add the benchmark series
    chart_gf = next(sh for sh in s.shapes if sh.has_chart)
    ch = chart_gf.chart
    mopo = list(ch.plots[0].series[0].values)
    mopo = [v if isinstance(v, (int, float)) else None for v in mopo]
    if len(mopo) != len(dates):
        mopo = [None] * len(dates)
    cd = CategoryChartData(number_format="0.0")
    cd.categories = dates
    cd.add_series("ADV MOPO USD Balanced*", mopo)
    cd.add_series(f"{BENCH} (USD, total return)", bench)
    ch.replace_data(cd)
    for i, (color, width) in enumerate(((ORANGE, 2.0), (NAVY, 1.5))):
        ser = ch.plots[0].series[i]
        ser.format.line.color.rgb = rgb(color)
        ser.format.line.width = Pt(width)
        ser.smooth = False
        ser.marker.style = XL_MARKER_STYLE.NONE
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.TOP
    ch.legend.include_in_layout = False
    ch.legend.font.size = Pt(8)
    ch.legend.font.name = FONT
    va = ch.value_axis
    va.minimum_scale = 80
    va.maximum_scale = 10 * int(max(bench) // 10 + 2)
    # placeholder note: move it to the empty upper-left area and reword
    for sh in list(s.shapes):
        if sh.has_text_frame and sh.text_frame.text.startswith("Chart fills after"):
            sh._element.getparent().remove(sh._element)
    text(s, 0.95, 3.6, 2.9, 0.4, [{"t": "MOPO line fills after the Bloomberg refresh", "size": 8, "color": GREY,
                                   "i": True}])
    # 3. KPI boxes -> comparison table
    kpi = [sh for sh in s.shapes if sh.shape_type == 1 and sh.has_text_frame
           and sh.text_frame.text.split("\n")[0] in ("3Y cumulative", "3Y annualised", "Weight with full 3Y history")]
    vals = {}
    for sh in kpi:
        lab, val = (sh.text_frame.text.split("\n") + [""])[:2]
        vals[lab] = val
        sh._element.getparent().remove(sh._element)
    ph = "[Bloomberg]"
    rows = [("", "YTD", "3Y cumulative", "3Y annualised"),
            ("ADV MOPO USD Balanced*", ph, vals.get("3Y cumulative", ph), vals.get("3Y annualised", ph)),
            (f"{BENCH} (USD)", f"{rytd * 100:+.1f}%", f"{r3 * 100:+.1f}%", f"{ra * 100:+.1f}%")]
    colw = [2.2, 1.1, 1.1, 1.1]
    t = table(s, 0.73, 2.5, sum(colw), 0.62, 3, 4, colw)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            if i == 0:
                set_cell(t.cell(i, j), v, bold=True, color="FFFFFF", fillc=ORANGE, size=8,
                         align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
            else:
                set_cell(t.cell(i, j), v, bold=(i == 1 or j == 0), size=9,
                         color=(ORANGE if i == 1 and j else NAVY), fillc="F2F2F2" if i == 1 else None,
                         align=PP_ALIGN.LEFT if j == 0 else PP_ALIGN.RIGHT)
    # 4. footnote
    for sh in s.shapes:
        if sh.has_text_frame and sh.text_frame.text.startswith("*Excluding illiquid"):
            p = sh.text_frame.paragraphs[0]
            r = p.add_run()
            r.text = (f" Benchmark: {BENCH}, proxied by the iShares MSCI ACWI ETF (USD) total return, dividends "
                      f"reinvested, net of ETF fees; source Yahoo Finance; YTD from {ytd0:%d.%m.%Y}.")
            f0 = p.runs[0].font
            for rr in p.runs:
                rr.font.size = Pt(6)
                rr.font.name = FONT
                rr.font.color.rgb = f0.color.rgb if f0.color and f0.color.type else rgb(GREY)
            sh.top = Inches(7.12)
    prs.save(deck_out)


if __name__ == "__main__":
    end = dt.date.fromisoformat(sys.argv[3]) if len(sys.argv) > 3 else \
        dt.date.today().replace(day=1) - dt.timedelta(days=1)
    main(sys.argv[1], sys.argv[2], end)
