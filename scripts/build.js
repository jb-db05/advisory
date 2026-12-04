const pptxgen = require("pptxgenjs");
const path = require("path");
const { applyTheme } = require("/root/.claude/skills/synced/f0d1cab3-dc48-427c-8834-39117e9dc0e3_1162dbb5-6b82-4884-9e40-0de8c67b8743/pptx/scripts/apply_theme.js");
const OUT = process.argv[2];

const THEME = {
  name: "Year-end review",
  headFontFace: "Calibri",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2A44", lt1: "FFFFFF", dk2: "4A5568", lt2: "F3F4F6",
    accent1: "FF6A13", accent2: "FFA41B", accent3: "FFC94A",
    accent4: "3C4B6B", accent5: "8A96AD", accent6: "2E9E83",
    hlink: "FF6A13", folHlink: "3C4B6B",
  },
};
const H = THEME.colors;
const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
pres.title = "Year-end portfolio review 2026 - Mr & Mrs P.";
const C = pres.SchemeColor;
const W = 13.333;
const FOOT = "Private & confidential  |  Mr & Mrs P. - Year-end portfolio review  |  Positions as of 30.11.2026";

pres.defineSlideMaster({
  title: "TITLE",
  background: { path: path.join(__dirname, "grad.png") },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.3, w: 11.7, h: 1.4, fontSize: 44, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 3.9, w: 11.7, h: 1.4, fontSize: 20, color: C.background1, align: "left", valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: C.background1 },
  margin: [0.5, 0.6, 0.6, 0.6],
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.9, fontSize: 30, bold: true, color: C.accent1, align: "left", valign: "middle", margin: 0 }, text: "" } },
    { text: { text: FOOT, options: { x: 0.6, y: 7.05, w: 10, h: 0.3, fontSize: 9, color: C.accent5, margin: 0, isTextBox: true } } },
  ],
  slideNumber: { x: 12.3, y: 7.05, w: 0.5, h: 0.3, fontSize: 9, color: H.accent5, align: "right" },
});

// ---------- helpers ----------
const fmt = (n) => Math.round(n).toLocaleString("en-US").replace(/,/g, "'");
const k = (n) => (n / 1000).toFixed(0) + "k";
function slide(title, section) {
  const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
  s.addText(title, { placeholder: "title" });
  return s;
}
function card(s, x, y, w, h, fill) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.08, fill: { color: fill || C.background2 }, line: { type: "none" } });
}
function txt(s, text, o) { s.addText(text, Object.assign({ isTextBox: true, margin: 0, valign: "top", fontSize: 14, color: C.text1 }, o)); }
function bullets(items, size) {
  return items.map((t, i) => {
    const runs = Array.isArray(t) ? t : [{ text: t }];
    return runs.map((r, j) => ({ text: r.text, options: Object.assign({ bullet: j === 0 ? { indent: 14 } : undefined, fontSize: size || 14, paraSpaceAfter: 6, breakLine: j === runs.length - 1 && i < items.length - 1 }, r.options || {}) }));
  }).flat();
}
const chartBase = {
  catAxisLabelColor: H.dk2, valAxisLabelColor: H.dk2, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
  dataLabelFontFace: "+mn-lt", legendFontFace: "+mn-lt", titleFontFace: "+mn-lt",
  catAxisLabelFontSize: 11, valAxisLabelFontSize: 10, dataLabelFontSize: 11, dataLabelColor: H.dk1,
  valGridLine: { color: "E5E7EB", size: 0.5 }, catGridLine: { style: "none" },
  showTitle: true, titleFontSize: 13, titleColor: H.dk1,
};
const PLACE = { fill: { color: "FFF3C4" }, line: { color: H.accent2, width: 1, dashType: "dash" } };

// ---------- DATA (from Mr_Mrs_P 1 Oct 26 to 30 Nov 26.xlsx) ----------
const acct = [
  { n: "Mr P.", mv: 6500624, cost: 6641843, inc: 102998, accr: 14412 },
  { n: "Mrs P.", mv: 4366385, cost: 4461633, inc: 69433, accr: 9595 },
];
const tot = { mv: 10867009, cost: 11103476, inc: 172431, accr: 24007 };

// ================= 1. Title =================
pres.addSection({ title: "Introduction" });
let s = pres.addSlide({ masterName: "TITLE", sectionTitle: "Introduction" });
s.addText("Year-end portfolio review 2026", { placeholder: "title" });
s.addText("Mr & Mrs P.  |  Income portfolios\nPositions and performance 1 October - 30 November 2026", { placeholder: "body" });
s.addNotes("Draft built without the official template file: port onto the house template before sending. Figures from the custody export 'Mr_Mrs_P 1 oct 26 to 30 nov 26'.");

// ================= 2. Key messages =================
s = slide("Two months in: capital dipped with markets, the income kept flowing", "Introduction");
const km = [
  { big: "-2.1%", lab: "Capital vs. invested cost", body: "USD -236k on USD 11.1m invested. All of it comes from equities and commodities in the November sell-off; the bond book is in positive territory. Losses are unrealised." },
  { big: "USD 172k", lab: "Contractual income per year", body: "About USD 14.4k a month from bonds, structured products and the fiduciary deposit, before equity and fund dividends. The portfolio has covered the scheduled payments to date." },
  { big: "5.7%", lab: "Average yield to maturity, direct bonds", body: "Yields locked in at purchase. Equities were bought as valuations compressed: the set-up favours a recovery, judged over years, not two months." },
];
km.forEach((c, i) => {
  const x = 0.6 + i * 4.1;
  card(s, x, 1.55, 3.85, 4.6);
  txt(s, c.big, { x: x + 0.3, y: 1.85, w: 3.3, h: 1.0, fontSize: 44, bold: true, color: i === 1 ? C.accent6 : C.accent1 });
  txt(s, c.lab, { x: x + 0.3, y: 2.9, w: 3.3, h: 0.6, fontSize: 15, bold: true });
  txt(s, c.body, { x: x + 0.3, y: 3.6, w: 3.3, h: 2.4, fontSize: 14, color: C.text2 });
});
txt(s, "Period: 1 October - 30 November 2026, the first two months of the mandate. \"YTD\" in this review means since inception.", { x: 0.6, y: 6.4, w: 12.1, h: 0.4, fontSize: 12, italic: true, color: C.text2 });

// ================= 3. At a glance =================
pres.addSection({ title: "Portfolio review" });
s = slide("Portfolio at a glance: two accounts, one strategy", "Portfolio review");
const hdr = ["", "Market value (USD)", "Invested cost (USD)", "Unrealised P/L (USD)", "vs. cost", "Contractual income p.a. (USD)", "Income yield on value"];
const row = (a) => [a.n, fmt(a.mv), fmt(a.cost), fmt(a.mv - a.cost), ((a.mv / a.cost - 1) * 100).toFixed(1) + "%", fmt(a.inc), ((a.inc / a.mv) * 100).toFixed(1) + "%"];
const cell = (t, o) => ({ text: t, options: o || {} });
const th = { bold: true, color: H.lt1, fill: { color: H.accent4 }, fontSize: 12, align: "center", valign: "middle" };
const rows = [hdr.map((h) => cell(h, th))];
acct.forEach((a) => rows.push(row(a).map((t, j) => cell(t, { fontSize: 14, align: j ? "right" : "left", color: H.dk1 }))));
rows.push(row(Object.assign({ n: "Combined" }, tot)).map((t, j) => cell(t, { fontSize: 14, bold: true, align: j ? "right" : "left", fill: { color: H.lt2 }, color: H.dk1 })));
s.addTable(rows, { x: 0.6, y: 1.5, w: 12.1, colW: [1.4, 1.75, 1.75, 1.8, 1.1, 2.3, 2.0], rowH: [0.6, 0.45, 0.45, 0.45], border: { type: "solid", color: "E5E7EB", pt: 0.75 }, fontFace: "Calibri" });
card(s, 0.6, 3.75, 5.9, 2.9);
txt(s, "Same blueprint in both accounts", { x: 0.85, y: 3.95, w: 5.4, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  "Mrs P.'s account holds the same lines at about two-thirds of Mr P.'s size",
  "Allocations differ by less than 0.3 percentage points per asset class",
  "Figures in the next slides are shown for the household; they apply to each account",
]), { x: 0.85, y: 4.45, w: 5.4, h: 2.1, isTextBox: true, margin: 0, color: C.text1, valign: "top" });
card(s, 6.8, 3.75, 5.9, 2.9);
txt(s, "How to read the numbers", { x: 7.05, y: 3.95, w: 5.4, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  "Unrealised P/L = market value minus purchase cost; nothing has been sold at a loss",
  "Contractual income = coupons and interest the holdings are scheduled to pay; equity and fund dividends come on top",
  "Accrued interest not yet paid: USD " + fmt(tot.accr),
]), { x: 7.05, y: 4.45, w: 5.4, h: 2.1, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 4. Asset class =================
s = slide("Allocation by asset class: half equities, half income assets", "Portfolio review");
const acLab = ["Equities", "Fixed income", "Structured products", "Commodities", "Money market", "Cash"];
const acVal = [48.6, 35.4, 8.0, 3.6, 2.9, 1.6];
s.addChart(pres.charts.DOUGHNUT, [{ name: "Asset class", labels: acLab.map((l, i) => l + "  " + acVal[i].toFixed(1) + "%"), values: acVal }], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 6.2, h: 5.4, holeSize: 55, title: "Household, % of market value",
  chartColors: [H.accent1, H.accent4, H.accent2, H.accent3, H.accent6, H.accent5],
  showPercent: false, showValue: false,
  showLegend: true, legendPos: "r", legendFontSize: 12, legendColor: H.dk1,
}));
card(s, 7.2, 1.5, 5.5, 5.2);
txt(s, "What sits in each bucket", { x: 7.45, y: 1.7, w: 5.0, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  [{ text: "Equities 48.6%: ", options: { bold: true } }, { text: "mostly broad index ETFs (S&P 500, MSCI World, EM, Japan, Eurozone), dividend ETFs and six direct lines" }],
  [{ text: "Fixed income 35.4%: ", options: { bold: true } }, { text: "nine investment-grade corporate bonds (2029-2031) and seven short-duration bond funds" }],
  [{ text: "Structured products 8.0%: ", options: { bold: true } }, { text: "four autocallables paying 8-8.3% p.a. on equity baskets; shown separately because their risk is equity-linked" }],
  [{ text: "Commodities 3.6%, cash and fiduciary deposit 4.5%: ", options: { bold: true } }, { text: "diversifier and liquidity buffer for the payments" }],
], 13), { x: 7.45, y: 2.2, w: 5.0, h: 4.4, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 5. Region & currency =================
s = slide("Allocation by region: US-centred, in line with our USD preference", "Portfolio review");
s.addChart(pres.charts.BAR, [{ name: "Region", labels: ["North America", "Global (diversified)", "Europe incl. UK & CH", "Emerging markets", "Cash & deposits", "Japan"], values: [48.0, 23.5, 13.8, 8.2, 4.5, 1.9] }], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 6.6, h: 5.3, barDir: "bar", title: "By region, % of market value", chartColors: [H.accent1],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisOrientation: "maxMin",
}));
s.addChart(pres.charts.BAR, [{ name: "Currency", labels: ["USD", "JPY", "EUR", "CHF", "GBP"], values: [93.0, 1.9, 1.9, 1.7, 1.5] }], Object.assign({}, chartBase, {
  x: 7.5, y: 1.4, w: 5.2, h: 2.9, barDir: "bar", title: "By currency, % of market value", chartColors: [H.accent4],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisOrientation: "maxMin",
}));
txt(s, "93% in US dollars matches the house view, which keeps EUR, CHF, GBP, JPY and EM currencies underweight against the USD. Global funds (MSCI World, semiconductors, biotech, structured baskets) are shown as \"Global\": we did not look through to their country weights.", { x: 7.5, y: 4.55, w: 5.2, h: 2.1, fontSize: 13, color: C.text2 });

// ================= 6. Equity sectors =================
s = slide("Equity sleeve by sector: diversified core, targeted satellites", "Portfolio review");
const secLab = ["Broad market index & active", "Dividend strategies", "Nasdaq-100 (tech-heavy)", "Health care (biotech)", "Information technology", "Consumer discretionary", "Communication services", "Financials", "Materials", "Defensive multi-sector fund"];
const secVal = [63.3, 12.3, 4.1, 3.5, 3.4, 3.3, 3.2, 3.1, 2.1, 1.8];
s.addChart(pres.charts.BAR, [{ name: "Sector", labels: secLab, values: secVal }], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 7.4, h: 5.4, barDir: "bar", title: "% of the equity sleeve (USD 5.3m)", chartColors: [H.accent1],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0.0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisOrientation: "maxMin",
}));
card(s, 8.3, 1.5, 4.4, 5.2);
txt(s, "Reading the sector mix", { x: 8.55, y: 1.7, w: 3.9, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  "Two-thirds sits in broad index funds that spread across all sectors",
  "Dividend ETFs (US Aristocrats, UK, Swiss) support the income goal",
  "Technology exposure is through the Nasdaq-100 fund, semiconductors ETF, Microsoft and Alphabet: about 11% of equities, the area hit hardest in November",
  "Corporate bonds add issuer diversity: Meta, NVIDIA, Novartis, JPMorgan, TD, Enbridge, Philip Morris, Airbnb, Equinix",
], 13), { x: 8.55, y: 2.2, w: 3.9, h: 4.4, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 7. Capital =================
s = slide("Capital: the dip is a market move, concentrated in equities", "Portfolio review");
s.addChart(pres.charts.BAR, [{ name: "Unrealised P/L", labels: ["Equities", "Commodities", "Structured products", "Cash & deposits", "Fixed income"], values: [-183198, -54812, -15752, -14, 17309] }], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 7.0, h: 5.3, barDir: "col", title: "Unrealised P/L vs. cost by asset class, household (USD)", chartColors: [H.accent1, H.accent1, H.accent1, H.accent5, H.accent6],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0", showLegend: false,
}));
card(s, 7.9, 1.5, 4.8, 5.2);
txt(s, "Why no drama", { x: 8.15, y: 1.7, w: 4.3, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  "-2.1% over two months, while the S&P 500 lost 8.6% in the week to 20 November alone and closed in correction",
  "Bonds held up: every direct bond is above its purchase cost or within 1.5% of it",
  "Nothing was sold: a loss only becomes permanent if we sell, and the income does not depend on selling",
  "Several equity lines were bought in early November, just before the sell-off: they now sit at lower prices with the same earnings outlook",
], 13), { x: 8.15, y: 2.2, w: 4.3, h: 4.4, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 8. Best / worst =================
s = slide("Best and worst performers since inception", "Portfolio review");
const perfHdr = ["Position", "Asset class", "Return (USD)"].map((h) => cell(h, th));
const best = [["SPDR S&P US Dividend Aristocrats ETF", "Equities", "+10.4%"], ["Polar Capital Biotechnology", "Equities", "+10.2%"], ["iShares Swiss Dividend ETF", "Equities", "+9.9%"], ["Amazon", "Equities", "+3.9%"], ["4.4% Novartis 2031", "Fixed income", "+1.9%"]];
const worst = [["iShares MSCI Global Semiconductors", "Equities", "-25.8%"], ["Alphabet A", "Equities", "-15.0%"], ["WisdomTree metals ETC (MTL)", "Commodities", "-12.8%"], ["Microsoft", "Equities", "-12.3%"], ["iShares MSCI EM IMI ETF", "Equities", "-10.8%"]];
const ptab = (data, col) => [perfHdr].concat(data.map((r) => r.map((t, j) => cell(t, { fontSize: 13, color: j === 2 ? col : H.dk1, bold: j === 2, align: j === 2 ? "right" : "left" }))));
txt(s, "Top 5", { x: 0.6, y: 1.4, w: 5.9, h: 0.4, fontSize: 18, bold: true, color: C.accent6 });
s.addTable(ptab(best, H.accent6), { x: 0.6, y: 1.85, w: 5.9, colW: [3.4, 1.4, 1.1], rowH: 0.42, border: { type: "solid", color: "E5E7EB", pt: 0.75 } });
txt(s, "Bottom 5", { x: 6.8, y: 1.4, w: 5.9, h: 0.4, fontSize: 18, bold: true, color: C.accent1 });
s.addTable(ptab(worst, "C2410C"), { x: 6.8, y: 1.85, w: 5.9, colW: [3.4, 1.4, 1.1], rowH: 0.42, border: { type: "solid", color: "E5E7EB", pt: 0.75 } });
card(s, 0.6, 4.6, 12.1, 2.1);
s.addText(bullets([
  "Winners are the defensive and income names: dividend ETFs and health care rose while technology fell",
  "Losers are concentrated in AI-linked technology (semiconductors, Alphabet, Microsoft), emerging markets and metals: the epicentre of the November sell-off, not a problem specific to the portfolio",
  "Time-weighted return in USD over each position's holding period (bought between 21 September and 16 November); returns are identical in both accounts",
], 13), { x: 0.85, y: 4.8, w: 11.6, h: 1.8, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 9. Income =================
s = slide("Income: the portfolio pays the rent", "Portfolio review");
s.addChart(pres.charts.BAR, [
  { name: "Direct bonds", labels: ["Mr P.", "Mrs P.", "Household"], values: [54334, 36361, 90695] },
  { name: "Structured products", labels: ["Mr P.", "Mrs P.", "Household"], values: [41964, 29052, 71016] },
  { name: "Fiduciary deposit", labels: ["Mr P.", "Mrs P.", "Household"], values: [6700, 4020, 10720] },
], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 6.6, h: 5.3, barDir: "col", barGrouping: "stacked", title: "Contractual income per year (USD)",
  chartColors: [H.accent4, H.accent2, H.accent6], showValue: true, dataLabelPosition: "ctr", dataLabelFormatCode: "#,##0", dataLabelColor: H.lt1,
  valAxisLabelFormatCode: "#,##0", showLegend: true, legendPos: "b", legendFontSize: 11, legendColor: H.dk1,
}));
card(s, 7.5, 1.5, 5.2, 2.3, "FFF3C4");
txt(s, "Income vs. payments due", { x: 7.75, y: 1.65, w: 4.7, h: 0.4, fontSize: 16, bold: true });
txt(s, [
  { text: "Contractual income: USD 14.4k / month (Mr P. 8.6k, Mrs P. 5.8k)", options: { breakLine: true } },
  { text: "Rent paid out: USD [____] / month  ", options: { bold: true, color: "C2410C", breakLine: true } },
  { text: "Income received since 1 Oct: USD [____]", options: { bold: true, color: "C2410C" } },
], { x: 7.75, y: 2.15, w: 4.7, h: 1.5, fontSize: 14, paraSpaceAfter: 6 });
card(s, 7.5, 4.0, 5.2, 2.7);
s.addText(bullets([
  "Coupons are paid whatever the bond price does: the November sell-off did not reduce them",
  "Dividends from the distributing equity ETFs come on top and are not in the chart",
  "Structured-product coupons depend on their underlying stocks staying above barrier levels: all four are within 3.4% of issue price",
  "Cash and fiduciary deposit (USD 0.49m) give a buffer to pay rents without selling",
], 12), { x: 7.75, y: 4.15, w: 4.7, h: 2.5, isTextBox: true, margin: 0, color: C.text1, valign: "top" });
s.addNotes("Fill the two yellow fields from the cash-flow statement before sending. Structured-product coupons: confirm in the term sheets whether they are fixed or conditional (barrier) - the chart assumes they are paid.");

// ================= 10. Market events =================
pres.addSection({ title: "Markets & outlook" });
s = slide("Our view on recent events: earnings delivered, share prices did not", "Markets & outlook");
const tiles = [
  { big: "+31.9%", lab: "Q3 S&P 500 earnings growth", body: "84% of companies beat estimates; a third quarter above +25%. Growth broadened: the \"other 493\" grew faster than the Magnificent 7." },
  { big: "-8.6%", lab: "S&P 500, week to 20 November", body: "Worst week since April 2025, in correction on 20 November. NVIDIA fell 33% from 6 November despite a beat and raise." },
  { big: "USD 595bn", lab: "Hyperscalers' funding gap 2027-28", body: "The culprit is cash flow, not earnings: AI capex keeps rising and must be financed with debt at higher rates." },
  { big: "5.13%", lab: "US 10-year yield, 16 November", body: "Inflation stays elevated (energy, AI demand); a December Fed hike is almost fully priced. Oil eased to ~USD 90 on Middle East de-escalation." },
];
tiles.forEach((t, i) => {
  const x = 0.6 + i * 3.05;
  card(s, x, 1.45, 2.85, 3.9);
  txt(s, t.big, { x: x + 0.2, y: 1.65, w: 2.45, h: 0.7, fontSize: 30, bold: true, color: C.accent1 });
  txt(s, t.lab, { x: x + 0.2, y: 2.4, w: 2.45, h: 0.6, fontSize: 13, bold: true });
  txt(s, t.body, { x: x + 0.2, y: 3.05, w: 2.45, h: 2.2, fontSize: 12, color: C.text2 });
});
card(s, 0.6, 5.55, 12.1, 1.2, C.accent4);
txt(s, [
  { text: "For your portfolio: ", options: { bold: true, color: H.accent3 } },
  { text: "the sell-off hit valuations of AI-linked names, not the earnings of the companies you own. Bonds, dividend payers and health care held up - exactly the role they play in an income portfolio." },
], { x: 0.85, y: 5.7, w: 11.6, h: 0.9, fontSize: 14, color: C.background1, valign: "middle" });

// ================= 11. Outlook macro =================
s = slide("2027 macro outlook: \"Moderation\" is our base case", "Markets & outlook");
s.addChart(pres.charts.BAR, [{ name: "Probability", labels: ["Moderation (base case)", "Overheating to recession", "Slowdown", "Stagflationary trap"], values: [45, 25, 20, 10] }], Object.assign({}, chartBase, {
  x: 0.6, y: 1.4, w: 6.2, h: 5.3, barDir: "bar", title: "Syz Macro Clock: 2027 scenario probabilities (%)", chartColors: [H.accent1, H.accent5, H.accent5, H.accent5],
  showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: '0"%"', valAxisHidden: true, valGridLine: { style: "none" }, showLegend: false, catAxisOrientation: "maxMin",
}));
const mac = [
  ["Growth", "Solid but slowing in early 2027 as rate hikes and past energy costs bite; capex and fiscal spending outside the US cushion it, support returns later in 2027"],
  ["Inflation", "Still elevated into Q1 2027, then easing as demand moderates and oil normalises (base case below USD 90/bbl)"],
  ["Central banks", "No aggressive cycle: Fed one hike in December and one in Q1 2027, then a stop; ECB and BoJ one more each in H1; SNB one hike in Q1 2027"],
  ["Main risks", "Hawkish central banks breaking the capex cycle, Middle East energy shock, debt sustainability (US, France)"],
];
mac.forEach((m, i) => {
  const y = 1.5 + i * 1.32;
  card(s, 7.1, y, 5.6, 1.18);
  txt(s, m[0], { x: 7.3, y: y + 0.12, w: 5.2, h: 0.3, fontSize: 14, bold: true, color: C.accent1 });
  txt(s, m[1], { x: 7.3, y: y + 0.45, w: 5.2, h: 0.7, fontSize: 12, color: C.text1 });
});

// ================= 12. House view =================
s = slide("Our house view going into 2027: stay invested, keep a buffer", "Markets & outlook");
const pil = [["Macro", "Neutral", H.accent2], ["Liquidity", "Moderately negative", H.accent5], ["Earnings growth", "Positive", H.accent6], ["Valuations", "Positive", H.accent6], ["Market factors", "Neutral", H.accent2]];
txt(s, "Five allocation pillars", { x: 0.6, y: 1.35, w: 6, h: 0.4, fontSize: 16, bold: true });
pil.forEach((p, i) => {
  const x = 0.6 + i * 2.44;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.85, w: 2.29, h: 1.1, rectRadius: 0.08, fill: { color: p[2] }, line: { type: "none" } });
  txt(s, [{ text: p[0], options: { bold: true, fontSize: 14, breakLine: true } }, { text: p[1], options: { fontSize: 13 } }], { x: x + 0.1, y: 1.9, w: 2.09, h: 1.0, align: "center", valign: "middle", color: C.background1 });
});
const taaHdr = ["Asset class", "House view", "Your portfolio"].map((h) => cell(h, th));
const taa = [
  ["Cash", "Overweight", "4.5% cash and fiduciary deposit: liquidity buffer for the rents"],
  ["Equities", "Neutral", "48.6%, diversified, with dividend and equal-weight tilts"],
  ["Fixed income", "Moderate underweight; shorter maturities preferred in credit", "35.4%, 2029-2031 corporate bonds and short-duration funds"],
  ["Gold / commodities", "Gold overweight; commodities neutral", "3.6% commodities"],
  ["Currencies", "USD preferred vs. EUR, CHF, GBP, JPY, EM", "93% in USD"],
];
s.addTable([taaHdr].concat(taa.map((r) => r.map((t, j) => cell(t, { fontSize: 12, color: H.dk1, bold: j === 0 })))), { x: 0.6, y: 3.25, w: 12.1, colW: [2.2, 4.4, 5.5], rowH: 0.42, border: { type: "solid", color: "E5E7EB", pt: 0.75 } });
txt(s, "Earnings and valuations are now both positive: the S&P 500 forward P/E has compressed while 2027 earnings forecasts keep rising (+16% in the US). Liquidity is the headwind to watch.", { x: 0.6, y: 6.25, w: 12.1, h: 0.6, fontSize: 13, italic: true, color: C.text2 });

// ================= 13. Themes =================
s = slide("2027 themes and where you are already positioned", "Markets & outlook");
const th4 = [
  ["Earnings broaden beyond AI", "Q3 growth of the \"other 493\" (+32.6%) outpaced the Magnificent 7 (+22.6%) for the first time since 2022.", "S&P 500 equal-weight ETF, dividend ETFs, Swiss and UK dividend funds"],
  ["AI: from capex to monetisation", "The market now wants proof of returns on AI spending. We watch compute prices, AI revenue and capex vs. operating cash flow.", "Semiconductors ETF, Microsoft, Alphabet: bought lower, kept for the recovery"],
  ["Carry in quality, short-dated credit", "Yields are attractive but spreads tight: we prefer shorter maturities, especially in high yield.", "Nine IG bonds at ~5.7% yield to maturity; short-duration HY and EM debt funds"],
  ["Real assets and the dollar", "Gold remains a preferred hedge against money debasement; the USD is supported near term by rate differentials.", "Commodities sleeve; 93% USD exposure"],
];
th4.forEach((t, i) => {
  const x = 0.6 + (i % 2) * 6.15, y = 1.45 + Math.floor(i / 2) * 2.7;
  card(s, x, y, 5.95, 2.5);
  txt(s, t[0], { x: x + 0.25, y: y + 0.18, w: 5.45, h: 0.4, fontSize: 16, bold: true, color: C.accent1 });
  txt(s, t[1], { x: x + 0.25, y: y + 0.65, w: 5.45, h: 1.0, fontSize: 13 });
  txt(s, [{ text: "In your portfolio: ", options: { bold: true } }, { text: t[2] }], { x: x + 0.25, y: y + 1.7, w: 5.45, h: 0.7, fontSize: 12, color: C.text2 });
});

// ================= 14. Conclusion =================
pres.addSection({ title: "Conclusion" });
s = slide("Conclusion: no changes, the plan is working as designed", "Conclusion");
const concl = [
  ["Capital", "Down 2.1% in two months of a long-term plan, fully explained by the November equity correction. Unrealised, and the holdings are positioned for the recovery."],
  ["Income", "USD 172k a year of contractual income, plus dividends, keeps paying the rents without forced selling."],
  ["Positioning", "Aligned with our 2027 house view: neutral equities, quality bonds, USD focus, liquidity buffer. No switches proposed."],
];
concl.forEach((c, i) => {
  const y = 1.45 + i * 1.3;
  s.addShape(pres.shapes.OVAL, { x: 0.6, y: y + 0.1, w: 0.8, h: 0.8, fill: { color: C.accent1 }, line: { type: "none" } });
  txt(s, String(i + 1), { x: 0.6, y: y + 0.1, w: 0.8, h: 0.8, fontSize: 24, bold: true, color: C.background1, align: "center", valign: "middle" });
  txt(s, c[0], { x: 1.65, y: y + 0.05, w: 6.0, h: 0.4, fontSize: 18, bold: true });
  txt(s, c[1], { x: 1.65, y: y + 0.45, w: 6.0, h: 0.8, fontSize: 13, color: C.text2 });
});
card(s, 8.0, 1.45, 4.7, 4.9);
txt(s, "What we keep monitoring", { x: 8.25, y: 1.65, w: 4.2, h: 0.4, fontSize: 16, bold: true });
s.addText(bullets([
  "Structured-product barriers (bank basket GS/UBS/MS is the furthest below issue, -3.4%)",
  "Cash buffer vs. upcoming rent payments",
  "AI-linked holdings vs. hyperscaler cash flow and capex guidance",
  "Fed path after the December meeting",
], 13), { x: 8.25, y: 2.15, w: 4.2, h: 4.1, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

// ================= 15. Notes & disclaimer =================
s = slide("Data notes and important information", "Conclusion");
s.addText(bullets([
  "Source: custody valuation export 1 October - 30 November 2026 (portfolios Mr P. and Mrs P.), values in USD; research: Syz Investment Conclusions (long version, November 2026) and Earnings Pulse (23 November 2026)",
  "Performance: time-weighted return in USD over each position's holding period. Capital change = market value minus total purchase cost. No portfolio-level time-weighted return was available in the export",
  "Contractual income = bond coupons x nominal, fiduciary rate x deposit, structured-product coupon rates x nominal (assumes coupons are paid). Excludes equity and fund dividends; several funds are accumulating share classes and pay no cash",
  "Region and sector classifications are ours, by fund mandate, without look-through; structured products shown as a separate class; the Leadenhall insurance-linked fund is kept in fixed income as in the custody report",
  "Forward P/E figures differ between sources (18.3x in Earnings Pulse vs. 16.5x in Investment Conclusions, different dates/methods)",
  "Past performance is not a reliable indicator of future results. The value of investments and the income from them can fall as well as rise. This document is for information only and is not a personalised recommendation",
], 12), { x: 0.6, y: 1.45, w: 12.1, h: 5.4, isTextBox: true, margin: 0, color: C.text1, valign: "top" });

(async () => {
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})();
