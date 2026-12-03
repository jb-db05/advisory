// Renders Material Symbols Rounded (filled) icons in the Syz icon style (Visual Guidelines 5.1-5.3):
//   <name>_g.png  glyph filled with the Syz orange gradient (Tiger 0% > Mango 50% > Gold 100%)
//   <name>_c.png  white glyph inside an orange-gradient circle (the "button" treatment)
//   <name>_w.png  white glyph, for orange or dark grounds
//   <name>_b.png  Blueberry Blue glyph, the flat secondary colourway
//
// Usage (from the skill folder):
//   npm pack @material-symbols/svg-400   &&  tar -xzf material-symbols-svg-400-*.tgz
//   node scripts/render_icons.js package/rounded scripts/icons.txt assets/icons
// Needs Node 18+ and Playwright with Chromium (npm i playwright && npx playwright install chromium).
const fs = require('fs');
const path = require('path');

let chromium;
try { ({ chromium } = require('playwright')); }
catch (e) { console.error('Playwright is missing: run `npm i playwright` then `npx playwright install chromium`.'); process.exit(1); }

const [srcDir, listFile, outDir] = process.argv.slice(2);
if (!srcDir || !listFile || !outDir) {
  console.error('Usage: node scripts/render_icons.js <svg dir: package/rounded> <icons.txt> <out dir>');
  process.exit(1);
}
const names = fs.readFileSync(listFile, 'utf8').split(/\r?\n/).map(s => s.trim()).filter(s => s && !s.startsWith('#'));
fs.mkdirSync(outDir, { recursive: true });

const GRAD = (id, diag) => `<linearGradient id="${id}" x1="0" y1="0" x2="1" y2="${diag ? 1 : 0}">` +
  '<stop offset="0" stop-color="#FF6C0E"/><stop offset=".5" stop-color="#FFA400"/><stop offset="1" stop-color="#FFC545"/></linearGradient>';

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 256, height: 256 } });
  const missing = [];
  for (const n of names) {
    const file = path.join(srcDir, `${n}-fill.svg`);
    if (!fs.existsSync(file)) { missing.push(n); continue; }
    const svg = fs.readFileSync(file, 'utf8');
    const d = (svg.match(/<path[^>]*\sd="([^"]+)"/) || [])[1];
    const vb = (svg.match(/viewBox="([^"]+)"/) || [])[1];
    if (!d || !vb) { missing.push(n); continue; }
    const [x0, y0, w] = vb.split(/\s+/).map(Number);
    const glyph = fill => `<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="${vb}"><defs>${GRAD('g', false)}</defs><path d="${d}" fill="${fill}"/></svg>`;
    const circle = `<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256" viewBox="0 0 256 256"><defs>${GRAD('g', true)}</defs>` +
      `<circle cx="128" cy="128" r="124" fill="url(#g)"/><g transform="translate(58 58) scale(${140 / w}) translate(${-x0} ${-y0})"><path d="${d}" fill="#FFFFFF"/></g></svg>`;
    const variants = { g: glyph('url(#g)'), c: circle, w: glyph('#FFFFFF'), b: glyph('#4B5F80') };
    for (const [k, s] of Object.entries(variants)) {
      await page.setContent(`<html><body style="margin:0;background:transparent">${s}</body></html>`);
      await page.locator('svg').screenshot({ path: path.join(outDir, `${n}_${k}.png`), omitBackground: true });
    }
  }
  await browser.close();
  console.log(`rendered ${names.length - missing.length} icons x 4 variants into ${outDir}`);
  if (missing.length) { console.error('not found (check the name at fonts.google.com/icons): ' + missing.join(', ')); process.exit(2); }
})();
