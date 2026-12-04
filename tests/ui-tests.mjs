// Browser tests for index.html. Run: node tests/ui-tests.mjs
// The ExcelJS CDN request is served from node_modules so the tests run offline;
// Google Fonts requests are aborted (the page must still work without them).
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { ROOT, INDEX } from './core.mjs';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
const ExcelJS = require('exceljs');
const EXCELJS_JS = fs.readFileSync(require.resolve('exceljs/dist/exceljs.min.js'));
const OUT = path.join(ROOT, 'tests', 'out'); fs.mkdirSync(OUT, { recursive: true });
const URL_ = 'file://' + INDEX;

let pass = 0, fail = 0; const results = [];
async function test(name, fn) {
  if (process.env.UI_TRACE) console.error('… ' + name);
  try { await fn(); pass++; results.push('PASS  ' + name); }
  catch (e) { fail++; results.push('FAIL  ' + name + '\n      ' + String(e && e.stack || e).split('\n').slice(0,3).join(' ')); }
}
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + 'expected ' + JSON.stringify(b) + ', got ' + JSON.stringify(a)); };
const ok = (c, m) => { if (!c) throw new Error(m || 'assertion failed'); };

// use Playwright's own browser, or the machine's one when that version isn't installed
const browser = await chromium.launch(fs.existsSync(chromium.executablePath()) || !fs.existsSync('/opt/pw-browsers/chromium') ? {} : { executablePath: '/opt/pw-browsers/chromium' });
async function newPage(opts = {}) {
  const ctx = await browser.newContext({ viewport: opts.viewport || { width: 1440, height: 900 }, colorScheme: opts.colorScheme || 'light',
    acceptDownloads: true, reducedMotion: 'reduce' });
  await ctx.route('https://cdn.jsdelivr.net/**', r => r.fulfill({ body: EXCELJS_JS, contentType: 'application/javascript' }));
  await ctx.route(/fonts\.(googleapis|gstatic)\.com/, r => r.abort());
  if (opts.blockStorage) await ctx.addInitScript(() => {
    Object.defineProperty(window, 'localStorage', { configurable: true, get() { throw new DOMException('blocked', 'SecurityError'); } });
  });
  const page = await ctx.newPage();
  page.errors = [];
  page.on('pageerror', e => page.errors.push(e.message));
  page.on('dialog', d => d.accept());
  await page.goto(URL_);
  await page.waitForFunction(() => !!window.ExcelJS && !!window.__tdApp);
  if (!opts.keepStorage) { await page.evaluate(() => { try { localStorage.clear(); } catch (e) {} }); await page.reload(); await page.waitForFunction(() => !!window.__tdApp); }
  return { ctx, page };
}
const FOUR = ['solid top cover 600x600 B125 Qnty 4', 'Solid top cover 1000x1000 D400 quantity 2',
  'Water gully cover 395x990 5 tons quantity 2', 'recess cover 900x600 5-ton quantity 4'];
async function typeLines(page, lines) {
  await page.fill('#quick', lines.join('\n'));
  await page.focus('#quick');
}
const lastToast = page => page.locator('#toasts .toast').last().textContent();

/* 1 */
await test('UI 1: paste four lines + Enter → 4 items and correct totals', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, FOUR);
  eq(await page.locator('#lineCheck li.ready').count(), 4, 'all four lines show green before adding');
  await page.keyboard.press('Enter');
  eq(await page.locator('#sumItems .item').count(), 4);
  eq(await page.inputValue('#quick'), '');
  const tot = await page.textContent('#totals');
  ok(tot.includes('₹2,93,100.00'), 'subtotal ' + tot); ok(tot.includes('₹52,758.00'), 'gst');
  eq(await page.textContent('#grandVal'), '₹3,45,858.00');
  eq(await page.textContent('#sumCount'), '4 items');
  eq(await lastToast(page), '4 items added.');
  const amts = await page.locator('#sumItems .amt').allTextContents();
  eq(amts.join('|'), '₹53,940|₹1,50,980|₹9,180|₹79,000');
  eq(page.errors.length, 0, page.errors.join());
  await page.screenshot({ path: path.join(OUT, 'ui-desktop.png'), fullPage: true });
  await ctx.close();
});

/* 2 + 3 + 4 */
await test('UI 2-4: valid lines added, invalid lines stay with plain errors', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, ['air water tight 750x750 c250 3 nos', 'solid top 777x777 b125 qty 1', 'recess cover 600x600 e600 qty 1']);
  await page.keyboard.press('Enter');
  eq(await page.locator('#sumItems .item').count(), 1);
  ok((await page.textContent('#sumItems')).includes('₹90,735'));
  eq(await page.inputValue('#quick'), 'solid top 777x777 b125 qty 1\nrecess cover 600x600 e600 qty 1');
  const errs = await page.locator('#lineCheck li.blocked .lc-text').allTextContents();
  ok(errs[0].includes('777 × 777 is not in the Solid Top MHC price list.'), errs[0]);
  ok(errs[1].includes("E600 is on request for this size, so it can't be priced here."), errs[1]);
  eq(await lastToast(page), '1 item added. 2 lines still need fixing.');
  await ctx.close();
});

/* Shift+Enter, merge, tank */
await test('UI 5-7: Shift+Enter newline, gully with frame group, tank 500 kg, merge duplicates', async () => {
  const { ctx, page } = await newPage();
  await page.focus('#quick');
  await page.keyboard.type('water gully 395x990 5 ton with frame qty 2');
  await page.keyboard.press('Shift+Enter');
  await page.keyboard.type('tank 600 qty 3');
  eq((await page.inputValue('#quick')).split('\n').length, 2);
  await page.keyboard.press('Enter');
  await typeLines(page, ['tank 600 qty 3']); await page.click('#quickAdd');
  eq(await page.locator('#sumItems .item').count(), 2);
  const txt = await page.textContent('#sumItems');
  ok(txt.includes('Water Gully Cover with frame') && txt.includes('× ₹7,975'), 'gully with frame');
  ok(txt.includes('Ø 600 mm, 500 kg') && txt.includes('× ₹5,925'), 'tank');
  eq(await page.inputValue('#sumItems .item:nth-child(2) input[data-act=qty]'), '6');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups[0].title, '‘THERMODRAIN’ FRP WATER GULLY COVER WITH FRAME');
  eq(M.groups[1].items[0].load, '500 KG');
  await ctx.close();
});

await test('UI picker: gully flag, frame toggle, on-request loads disabled, step-down, add & merge', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="gully"]');
  eq(await page.textContent('#sizeHint'), 'Sizes are cover out-to-out, as printed on the quotation');
  ok(await page.isVisible('#frameWrap'));
  await page.click('[data-shape="Square"]');
  await page.click('[data-size="s900"]');
  ok((await page.textContent('[data-size="s900"]')).includes('966 × 966') && (await page.textContent('[data-size="s900"]')).includes('opening 900 × 900'));
  ok(await page.isDisabled('[data-load="5"]')); ok((await page.textContent('[data-load="5"]')).includes('On request'));
  await page.click('[data-load="4"]');
  ok(await page.isVisible('#abFlag'), 'flag visible for gully|s900|D400|without');
  eq(await page.getAttribute('[data-load="4"]', 'aria-pressed'), 'true');
  await page.click('[data-frame="with"]');
  ok(await page.isHidden('#abFlag'), 'flag hidden with frame');
  eq(await page.getAttribute('[data-frame="with"]', 'aria-pressed'), 'true');
  // step-down: solid s900 E600 → twin row (only 2.5 T priced) → 2.5 T, never up
  await page.click('[data-prod="solid"]'); await page.click('[data-shape="Square"]'); await page.click('[data-size="s900"]');
  await page.click('[data-load="5"]');
  await page.click('[data-size="s900t"]');
  eq(await page.getAttribute('[data-load="0"]', 'aria-pressed'), 'true');
  ok((await page.textContent('[data-size="s900t"]')).includes('2 covers, 1 MS frame'));
  eq((await page.textContent('#abPrice')).startsWith('₹22,635'), true);
  await page.click('#abPlus'); await page.click('#abPlus');
  eq(await page.textContent('#abAdd'), 'Add 3 to quote, ₹67,905');
  await page.click('#abAdd');
  eq(await page.inputValue('#abQty'), '1', 'quantity resets to 1 after adding');
  eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹22,635');
  await page.click('#abAdd');
  eq(await page.locator('#sumItems .item').count(), 1);
  eq(await page.inputValue('#sumItems input[data-act=qty]'), '4', 'same item merges: 3 + 1');
  // tank shows single 500 kg button
  await page.click('[data-prod="tank"]');
  eq(await page.locator('#loadGrid button').count(), 1);
  eq((await page.textContent('#loadGrid')).includes('500 kg'), true);
  await ctx.close();
});

await test('UI: download blocked without company name (focuses the field)', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, ['solid 600x600 b125 qty 1']); await page.keyboard.press('Enter');
  ok((await page.textContent('#ready')).startsWith('To download'));
  await page.click('#btnDownload');
  eq(await page.evaluate(() => document.activeElement.id), 'f_company');
  ok((await lastToast(page)).includes('company name'));
  await ctx.close();
});

await test('UI 8: download .xlsx (48% discount), filename, formulas, serial +1', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, FOUR); await page.keyboard.press('Enter');
  await page.fill('#f_company', 'Acme Infra Pvt. Ltd.');
  await page.fill('#f_cityCode', 'bglr');
  await page.click('#moreBox summary');
  await page.fill('#f_serial', '25');
  await page.fill('#f_qdate', '2026-09-24');
  eq(await page.textContent('#hdrRef'), 'THERMODRAIN/QTN/TP1-BGLR/025/2026-27');
  await page.fill('#discount', '48'); await page.click('#discApply');
  ok((await page.textContent('#totals')).includes('Less discount @48%'));
  ok((await page.textContent('#ready')).startsWith('Ready.'));
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  eq(dl.suggestedFilename(), 'QTN_025_Acme_Infra_Pvt_Ltd.xlsx');
  const file = path.join(OUT, 'ui-download.xlsx'); await dl.saveAs(file);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file);
  const ws = wb.getWorksheet('Quotation');
  const labels = []; ws.eachRow((row, rn) => { const v = row.getCell(5).value; if (typeof v === 'string' && /TOTAL|Discount|GST @/.test(v)) labels.push([v, row.getCell(8).value, rn]); });
  eq(labels.map(l => l[0]).join(' | '), 'TOTAL | PLUS GST @ 18% | TOTAL', 'lines at net rate, GST on the net total');
  eq(labels[0][1].result, 152412); eq(labels[2][1].result, 179846.16);
  const vals = []; ws.eachRow(row => row.eachCell(c => vals.push(c.value)));
  ok(vals.includes('NET RATE /PC (RS)') && vals.includes(7012.2), 'net rate column (13485 less 48%)');
  eq(await page.inputValue('#f_serial'), '26');
  eq(await page.textContent('#hdrRef'), 'THERMODRAIN/QTN/TP1-BGLR/026/2026-27');
  ok((await page.locator('#toasts .toast').allTextContents()).some(t => t === 'Saved. Next quotation will be no. 026.'));
  await ctx.close();
});

await test('UI: claude downloads API is used when present', async () => {
  const { ctx, page } = await newPage();
  await page.evaluate(() => { window.__saved = null; window.claude = { use: async (k) => k === 'downloads' ? { save: async (o) => { window.__saved = { name: o.filename, size: o.data.size }; } } : null }; });
  await typeLines(page, ['tank 600 qty 3']); await page.keyboard.press('Enter');
  await page.fill('#f_company', 'Tank Co');
  await page.click('#btnDownload');
  await page.waitForFunction(() => window.__saved);
  const s = await page.evaluate(() => window.__saved);
  eq(s.name, 'QTN_001_Tank_Co.xlsx'); ok(s.size > 4000);
  await ctx.close();
});

await test('UI: preview dialog, WhatsApp text, persistence, new quotation keeps terms', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, FOUR); await page.keyboard.press('Enter');
  await page.fill('#f_company', 'Acme'); await page.fill('#f_contact', 'Mr Rao');
  await page.click('#btnPreview');
  ok(await page.isVisible('#pvDlg'));
  const paper = await page.textContent('#paper');
  ok(paper.includes('PLUS GST @ 18%') && paper.includes('3,45,858.00') && paper.includes('KIND ATTN'));
  await page.click('#pvClose');
  const wa = await page.evaluate(() => TD.whatsappText(window.__tdApp.model()));
  ok(wa.includes('*Grand total (incl. 18% GST): ₹3,45,858.00*'), wa);
  ok(wa.includes('*‘THERMODRAIN’ FRP MANHOLE COVERS WITH FRAME*'));
  await page.click('#btnCopy');
  await page.waitForTimeout(150);
  ok((await lastToast(page)).startsWith('Copied') || (await lastToast(page)).startsWith('Couldn'));
  // persistence
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.locator('#sumItems .item').count(), 4);
  eq(await page.inputValue('#f_company'), 'Acme');
  // new quotation (confirm auto-accepted)
  await page.click('#moreBox summary'); await page.fill('#f_signedBy', 'A N OTHER');
  await page.click('#btnNew');
  eq(await page.locator('#sumItems .item').count(), 0);
  eq(await page.inputValue('#f_company'), ''); eq(await page.inputValue('#f_contact'), '');
  eq(await page.inputValue('#f_signedBy'), 'A N OTHER');
  ok((await page.textContent('#sumItems')).includes('No items yet.'));
  await ctx.close();
});

await test('UI: transport choice and payment slabs (presets, add, remove, 100% check blocks download)', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, ['solid 600x600 b125 qty 1']); await page.keyboard.press('Enter');
  await page.fill('#f_company', 'Slab Co');
  await page.click('#moreBox summary');
  eq(await page.inputValue('#f_transportMode'), 'Ex-works');
  ok((await page.textContent('#transportHint')).endsWith('EX-WORKS PANVEL'));
  await page.selectOption('#f_transportMode', 'CIF');
  await page.fill('#f_transportPlace', 'Jebel Ali');
  ok((await page.textContent('#transportHint')).endsWith('CIF JEBEL ALI'));
  await page.selectOption('#f_transportMode', 'Extra');
  ok(await page.isHidden('#placeFld'));
  await page.selectOption('#f_transportMode', 'FOB');
  await page.fill('#f_transportPlace', 'Nhava Sheva');
  await page.click('#payPresets button:nth-child(3)'); // 30 / 70
  eq(await page.locator('#slabList .slab').count(), 2);
  await page.fill('#sp1', '60');
  ok((await page.textContent('#slabTotal')).includes('add up to 90%'));
  ok((await page.textContent('#ready')).includes('fix the payment slabs'));
  await page.click('#btnDownload');
  ok((await lastToast(page)).includes('add up to 90%'));
  await page.click('#slabAdd');
  eq(await page.inputValue('#sp2'), '10');
  eq(await page.evaluate(() => document.activeElement.id), 'ss2');
  await page.keyboard.type('WITHIN 30 DAYS OF DELIVERY');
  ok((await page.textContent('#slabTotal')).startsWith('Total 100%'));
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  const file = path.join(OUT, 'ui-slabs.xlsx'); await dl.saveAs(file);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file); const ws = wb.getWorksheet('Quotation');
  const terms = {}; ws.eachRow(row => { const k = row.getCell(4).value; if (typeof k === 'string') terms[k] = row.getCell(5).value; });
  eq(terms.TRANSPORTATION, ': FOB NHAVA SHEVA');
  eq(terms.PAYMENTS, ': 30 % ADVANCE WITH PO\n  60 % BEFORE DISPATCH\n  10 % WITHIN 30 DAYS OF DELIVERY');
  // remove a slab, reload: settings persist
  await page.click('#slabList .slab:nth-child(3) .rm');
  eq(await page.locator('#slabList .slab').count(), 2);
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.inputValue('#f_transportMode'), 'FOB'); eq(await page.inputValue('#f_transportPlace'), 'Nhava Sheva');
  eq(await page.locator('#slabList .slab').count(), 2);
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: old saved terms (free-text transport/payments) are migrated', async () => {
  const { ctx, page } = await newPage();
  await page.evaluate(() => localStorage.setItem('td_qtn_fields', JSON.stringify({ company: 'Old', transport: 'Extra', payments: '100 % ADVANCE', serial: 7 })));
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.inputValue('#f_transportMode'), 'Extra');
  eq(await page.inputValue('#sp0'), '100'); eq(await page.inputValue('#ss0'), 'ADVANCE');
  eq(await page.inputValue('#f_serial'), '7');
  await ctx.close();
});

await test('UI: live checklist (grey while missing, green when every detail is filled)', async () => {
  const { ctx, page } = await newPage();
  await page.focus('#quick'); await page.keyboard.type('solid');
  const chips = async () => (await page.locator('#lineCheck .chip').evaluateAll(els => els.map(e => (e.classList.contains('done') ? '+' : '-') + e.textContent.replace(/, (filled|missing)$/, ''))));
  eq((await chips()).join(' '), '-Product -Size -Load class -Qty', '"solid" alone is not the full name');
  ok((await page.textContent('#lineCheck .lc-text')).includes('full product name (e.g. solid top cover)'));
  await page.keyboard.type(' top');
  eq((await chips()).join(' '), '+✓Product -Size -Load class -Qty');
  eq(await page.locator('#lineCheck li.pending').count(), 1, 'grey, not red, while details are missing');
  eq(await page.locator('#lineCheck li.blocked, #lineCheck li.ready').count(), 0);
  ok((await page.textContent('#lineCheck .lc-text')).includes('Still needed: size, load class, qty.'));
  await page.keyboard.type(' 600x600 b125');
  eq((await chips()).join(' '), '+✓Product +✓Size +✓Load class -Qty');
  eq(await page.locator('#lineCheck li.ready').count(), 0, 'not green until qty is given');
  await page.keyboard.type(' qty 4');
  eq(await page.locator('#lineCheck li.ready').count(), 1, 'green once every detail is filled');
  ok((await page.textContent('#lineCheck .lc-text')).includes('4 nos × ₹13,485 = ₹53,940'));
  // chamber needs a price; second line shows its own checklist
  await page.keyboard.press('Shift+Enter'); await page.keyboard.type('chamber 1000x1000x600 two sided B125 qty 2');
  const rows = page.locator('#lineCheck li');
  eq(await rows.count(), 2);
  ok((await rows.nth(1).textContent()).includes('Still needed: price.'));
  await page.keyboard.type(' price 45000');
  eq(await page.locator('#lineCheck li.ready').count(), 2);
  eq((await page.textContent('#quickAdd')).trim(), 'Add 2');
  await page.keyboard.press('Enter');
  eq(await page.locator('#sumItems .item').count(), 2);
  eq(await page.locator('#lineCheck li').count(), 0, 'checklist clears once lines are added');
  // the Add button sits inside the text box
  const tb = await page.locator('#quick').boundingBox(), bb = await page.locator('#quickAdd').boundingBox();
  ok(bb.x >= tb.x && bb.x + bb.width <= tb.x + tb.width && bb.y >= tb.y && bb.y + bb.height <= tb.y + tb.height, 'Add inside the box');
  await ctx.close();
});

await test('UI: custom chamber, MS frame with typed price, recess depth', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="custom"]');
  ok(await page.isVisible('#customWrap')); ok(await page.isHidden('#stdWrap'));
  await page.fill('#cName', 'FRP Inspection Chamber');
  await page.fill('#cL', '1200'); await page.fill('#cW', '900'); await page.fill('#cH', '750');
  await page.click('[data-finish="double"]'); await page.click('[data-load="4"]');
  eq(await page.getAttribute('[data-frame="ms"]', 'aria-pressed'), 'true', 'chambers default to MS frame');
  ok(await page.isDisabled('#abAdd'), 'no price yet');
  await page.fill('#abPriceIn', '52000');
  eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹52,000');
  await page.click('#abAdd');
  const sum = await page.textContent('#sumItems');
  ok(sum.includes('FRP Inspection Chamber, with MS frame') && sum.includes('1200 × 900 × 750 mm, two-sided finish, D400'), sum);
  // single solid cover: no MS frame option; without frame needs a price
  await page.click('[data-prod="solid"]'); await page.click('[data-shape="Square"]'); await page.click('[data-size="s600"]'); await page.click('[data-load="2"]');
  eq((await page.textContent('#abPrice')).startsWith('₹13,485'), true);
  eq(await page.locator('#frameSeg [data-frame="ms"]').count(), 0, 'no MS frame on a single cover');
  await page.click('[data-frame="none"]');
  ok(await page.isVisible('#abManual')); ok(await page.isDisabled('#abAdd'));
  await page.fill('#abPriceIn', '15000'); await page.click('#abAdd');
  // recess depth
  await page.click('[data-prod="recess"]'); ok(await page.isVisible('#depthWrap'));
  await page.click('#depthWrap [data-depth="75"]');
  ok((await page.textContent('#abSpec')).includes('recess depth 75 mm'));
  await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups.map(g => g.title).join(' | '), '‘THERMODRAIN’ FRP INSPECTION CHAMBER WITH MS FRAME | ‘THERMODRAIN’ FRP MANHOLE COVERS WITHOUT FRAME | ‘THERMODRAIN’ FRP/GRP RECESS COVER WITH FRAME');
  ok(M.groups[2].items[0].wording.endsWith('recess depth 75mm'));
  // manual price can be changed in the summary
  await page.fill('#sumItems .item:nth-child(2) input[data-act=price]', '16000'); await page.press('#sumItems .item:nth-child(2) input[data-act=price]', 'Tab');
  ok((await page.textContent('#sumItems .item:nth-child(2) .amt')).includes('₹16,000'));
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: per-item discounts, average discount, apply to all; US$ export mode has no GST', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, ['solid 600x600 b125 qty 4', 'recess 900x600 5 ton qty 4']); await page.keyboard.press('Enter');
  await page.fill('#sumItems .item:nth-child(1) input[data-act=disc]', '10');
  await page.fill('#sumItems .item:nth-child(2) input[data-act=disc]', '20');
  const tot = await page.textContent('#totals');
  ok(tot.includes('Less discount, average 15.94%') && tot.includes('−₹21,194.00'), tot);
  await page.click('#f_company');
  eq(await page.inputValue('#discount'), '15.94', 'discount box shows the average of all items');
  await page.fill('#discount', '12'); await page.click('#discApply');
  eq(await page.inputValue('#sumItems .item:nth-child(2) input[data-act=disc]'), '12');
  ok((await page.textContent('#totals')).includes('Less discount @12%'));
  // GST mode: no USD anywhere, rate box hidden
  ok(await page.isHidden('#rateFld'));
  for (const sel of ['#sumItems', '#totals', '#grandVal']) ok(!(await page.textContent(sel)).includes('US$'), 'no US$ amounts in GST mode: ' + sel);
  // US$ export: no GST, rate required
  eq(await page.getAttribute('#modeToggle', 'aria-checked'), 'false');
  await page.click('#modeToggle');
  eq(await page.getAttribute('#modeToggle', 'aria-checked'), 'true');
  ok(await page.isVisible('#rateFld'));
  eq(await page.textContent('#grandVal'), 'US$ —');
  await page.fill('#f_company', 'USD Co');
  ok((await page.textContent('#ready')).includes('exchange rate'));
  await page.click('#btnDownload');
  eq(await page.evaluate(() => document.activeElement.id), 'f_usdRate');
  await page.fill('#f_usdRate', '88.5');
  const tot2 = await page.textContent('#totals');
  ok(!tot2.includes('GST') && tot2.includes('US$'), tot2);
  eq(await page.textContent('#grandLabel'), 'Total in US$, export, no GST');
  ok((await page.textContent('#sumItems')).includes('= US$ 152.37'));
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  const file = path.join(OUT, 'ui-usd.xlsx'); await dl.saveAs(file);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file); const ws = wb.getWorksheet('Quotation');
  const all = []; ws.eachRow(row => row.eachCell(c => all.push(String(c.value && c.value.formula ? '' : c.value))));
  ok(all.includes('NET RATE /PC (US$)') && all.includes('TOTAL (US$)'), 'US$ quotation with net rates');
  ok(!all.some(v => /ADD : GST|INCL\. 18% GST/.test(v)), 'no GST rows');
  // back to GST: USD disappears again
  await page.click('#modeToggle');
  ok((await page.textContent('#totals')).includes('Add GST @18%')); ok(!(await page.textContent('#totals')).includes('US$'));
  ok(await page.isHidden('#rateFld'));
  await ctx.close();
});

await test('UI: Net rate / MRP switch changes the quotation, not the total', async () => {
  const { ctx, page } = await newPage();
  await typeLines(page, ['solid top 600x600 b125 qty 4']); await page.keyboard.press('Enter');
  await page.fill('#sumItems .item:nth-child(1) input[data-act=disc]', '10');
  eq(await page.getAttribute('#showToggle', 'aria-checked'), 'false', 'net rate by default');
  const grand1 = await page.textContent('#grandVal');
  let M = await page.evaluate(() => window.__tdApp.model());
  eq(M.priceHdr, 'NET RATE /PC (RS)'); eq(M.groups[0].items[0].price, 12136.5);
  await page.click('#showToggle');
  eq(await page.getAttribute('#showToggle', 'aria-checked'), 'true');
  ok((await page.textContent('#showHint')).startsWith('Each product at its list price (MRP)'));
  M = await page.evaluate(() => window.__tdApp.model());
  eq(M.priceHdr, 'PRICE /PC (RS)'); eq(M.groups[0].items[0].price, 13485);
  eq(M.totalRows.map(r => r.label).join(' | '), 'TOTAL | Less Discount @10% | TOTAL | PLUS GST @ 18% | TOTAL');
  eq(await page.textContent('#grandVal'), grand1, 'same grand total');
  await page.fill('#f_company', 'Acme'); await page.keyboard.press('Escape');
  await page.click('#btnPreview'); const paper = await page.textContent('#paper');
  ok(paper.includes('Less Discount @10%') && paper.includes('13,485.00'), 'preview shows MRP and the discount'); await page.click('#pvClose');
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.getAttribute('#showToggle', 'aria-checked'), 'true', 'choice is remembered');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: add a new size to the price list; it shows in the picker and stays after reload', async () => {
  const { ctx, page } = await newPage();
  await page.click('#sizesBox summary');
  eq((await page.textContent('#sizesBadge')).trim(), 'None added');
  await page.selectOption('#ns_prod', 'solid'); await page.selectOption('#ns_shape', 'Rectangular');
  await page.fill('#ns_a', '1100'); await page.fill('#ns_b', '700');
  await page.fill('#ns_p2', '21000'); await page.fill('#ns_p4', '36000');
  await page.click('#ns_save');
  ok((await lastToast(page)).includes('Solid Top MHC · 1100 × 700 mm added to the price list'), await lastToast(page));
  eq((await page.textContent('#sizesBadge')).trim(), '1 size added');
  eq(await page.getAttribute('[data-size="r1100x700"]', 'aria-pressed'), 'true', 'selected in the picker');
  ok((await page.textContent('[data-size="r1100x700"]')).includes('added size'));
  await page.click('[data-load="2"]'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹21,000');
  ok(await page.isDisabled('[data-load="3"]'), 'empty price = on request');
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  await typeLines(page, ['solid top 1100x700 d400 qty 2']); await page.keyboard.press('Enter');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups[0].items[0].price, 36000); eq(M.groups[0].items[0].wording, '1100mm X 700mm');
  // duplicates refused; cannot delete while in the quotation; then delete
  await page.click('#sizesBox summary');
  await page.selectOption('#ns_prod', 'solid'); await page.selectOption('#ns_shape', 'Square'); await page.fill('#ns_a', '600'); await page.fill('#ns_p0', '1');
  await page.click('#ns_save'); ok((await lastToast(page)).includes('already in the Solid Top MHC price list'));
  await page.click('[data-ns-del="0"]'); ok((await lastToast(page)).includes('Remove it from the quotation first'));
  await page.click('#btnClear'); await page.click('[data-ns-del="0"]');
  eq((await page.textContent('#sizesBadge')).trim(), 'None added');
  eq(await page.locator('[data-size="r1100x700"]').count(), 0);
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: fits every screen size; finger-sized controls on touch screens', async () => {
  const sizes = [[320, 640], [360, 740], [390, 844], [600, 960], [768, 1024], [740, 360], [1024, 768], [1280, 800], [1920, 1080], [2560, 1440]];
  for (const [w, h] of sizes) {
    const touch = w < 1024;
    const { ctx, page } = await newPage({ viewport: { width: w, height: h } });
    if (touch) { await ctx.close(); }
    const c2 = touch ? await browser.newContext({ viewport: { width: w, height: h }, hasTouch: true, isMobile: w < 900 }) : null;
    const pg = touch ? await c2.newPage() : page;
    if (touch) { await c2.route(/fonts\.|cdn\.|cdnjs/, r => r.abort()); await pg.goto(URL_); await pg.waitForFunction(() => !!window.__tdApp); }
    await pg.fill('#quick', 'solid top 600x600 b125 qty 4 10% disc\nchamber 1000x1000x600 b125 price 45000 qty 2'); await pg.press('#quick', 'Enter');
    await pg.evaluate(() => document.querySelectorAll('details.more').forEach(d => d.open = true));
    const r = await pg.evaluate(({ w, touch }) => {
      const out = { h: document.documentElement.scrollWidth - w, off: [], small: [] };
      for (const e of document.querySelectorAll('body *')) {
        if (e.offsetParent === null || e.closest('.mbar,.toasts,dialog,.sr-only')) continue;
        const rc = e.getBoundingClientRect(); if (!rc.width) continue;
        if (rc.right > w + 1 || rc.left < -1) out.off.push(e.id || e.className || e.tagName);
        if (touch && /^(BUTTON|INPUT|SELECT|TEXTAREA)$/.test(e.tagName) && !/checkbox|file/.test(e.type) && rc.height < 43.5) out.small.push((e.id || e.className || e.textContent.trim().slice(0, 15)) + ' ' + Math.round(rc.height));
      }
      return out;
    }, { w, touch });
    eq(r.h, 0, w + 'x' + h + ' scrolls sideways'); eq(r.off.slice(0, 5).join(', '), '', w + 'x' + h + ' off screen');
    eq(r.small.slice(0, 6).join(', '), '', w + 'x' + h + ' controls smaller than a fingertip');
    if (touch) { const fs = await pg.evaluate(() => parseFloat(getComputedStyle(document.querySelector('#f_company')).fontSize)); ok(fs >= 16, 'inputs 16px+ so iPhone does not zoom: ' + fs); }
    await (c2 || ctx).close();
  }
});

await test('UI: Export client data (Excel) lists every quoted product for every client', async () => {
  const { ctx, page } = await newPage();
  await page.click('#custExport');
  ok((await lastToast(page)).startsWith('No client data yet'), 'empty: explains');
  const dlQuote = async (company, city, lines) => {
    await typeLines(page, lines); await page.keyboard.press('Enter');
    await page.fill('#f_company', company); await page.keyboard.press('Escape'); await page.fill('#f_city', city);
    await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
    await page.click('#btnClear').catch(() => {});
  };
  await dlQuote('Brigade Infra', 'Bengaluru', ['solid top 600x600 b125 qty 4', 'FRP grating 1001x366x40 5 ton price 3671 qty 235']);
  await dlQuote('Indian Oil Corporation', 'Mumbai', ['air water tight 600x600 2.5 ton qty 27']);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#custExport')]);
  ok(/^THERMODRAIN_client_data_\d{4}-\d{2}-\d{2}\.xlsx$/.test(dl.suggestedFilename()), dl.suggestedFilename());
  const file = path.join(OUT, 'ui-client-data.xlsx'); await dl.saveAs(file);
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(file); const ws = wb.getWorksheet('Client data');
  eq(ws.getRow(1).values.slice(1).join('|'), 'Date|Quotation ref|Client name|City|Product|Size|Load class|Qty|Discount %|Net rate /pc|Value (excl. GST)|Quote value (incl. GST)|Currency');
  const rows = []; ws.eachRow((r, n) => { if (n > 1) rows.push(r.values.slice(1)); });
  const clients = rows.map(r => r[2]);
  ok(clients.includes('BRIGADE INFRA') && clients.includes('INDIAN OIL CORPORATION'), clients.join());
  const g = rows.find(r => String(r[5]).startsWith('366mm W X 1001mm L'));
  ok(g && g[6] === '5 Ton UDL' && g[7] === 235 && g[3] === 'BENGALURU', JSON.stringify(g));
  ok(rows.some(r => r[2] === 'INDIAN OIL CORPORATION' && r[5] === '600mm X 600mm' && r[6] === '2.5 Ton' && r[7] === 27), 'A&W row');
  ok((await lastToast(page)).startsWith('Client data exported:'), await lastToast(page));
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: saved customers (save, pick, delete, auto-save on download, persists)', async () => {
  const { ctx, page } = await newPage();
  await page.evaluate(() => localStorage.removeItem('td_customers'));
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  await page.fill('#f_company', 'Brigade Infra'); await page.fill('#f_address', 'No. 29, Brigade Road');
  await page.fill('#f_city', 'Bengaluru'); await page.fill('#f_cityCode', 'BGLR'); await page.fill('#f_contact', 'Mr Rao');
  await page.click('#custSave');
  ok((await lastToast(page)).startsWith('Customer saved'));
  await page.click('#btnNew');
  eq(await page.inputValue('#f_company'), ''); eq(await page.inputValue('#f_address'), '');
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  await page.selectOption('#custPick', { label: 'Brigade Infra, Bengaluru' });
  eq(await page.inputValue('#f_address'), 'No. 29, Brigade Road'); eq(await page.inputValue('#f_cityCode'), 'BGLR'); eq(await page.inputValue('#f_contact'), 'Mr Rao');
  ok((await page.textContent('#hdrRef')).includes('TP1-BGLR'));
  // auto-save on download
  await typeLines(page, ['tank 600 qty 1']); await page.keyboard.press('Enter');
  await page.fill('#f_company', 'Prestige Estates'); await page.fill('#f_city', 'Mysuru');
  await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  const opts = await page.locator('#custPick option').allTextContents();
  ok(opts.includes('Prestige Estates, Mysuru') && opts.includes('Brigade Infra, Bengaluru'), opts.join());
  await page.selectOption('#custPick', { label: 'Brigade Infra, Bengaluru' });
  await page.click('#custDel');
  ok(!(await page.locator('#custPick option').allTextContents()).includes('Brigade Infra, Bengaluru'));
  await ctx.close();
});

await test('UI: no stale typed price, serial stays consistent, twin frame wording', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="solid"]'); await page.click('[data-shape="Square"]'); await page.click('[data-size="s600"]'); await page.click('[data-load="2"]');
  await page.click('[data-frame="none"]'); await page.fill('#abPriceIn', '15000');
  eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹15,000');
  await page.click('[data-size="s900"]');
  eq(await page.inputValue('#abPriceIn'), '', 'price cleared after size change');
  ok(await page.isDisabled('#abAdd'), 'cannot add without a fresh price');
  await page.fill('#abPriceIn', '21000'); await page.click('[data-load="3"]');
  eq(await page.inputValue('#abPriceIn'), '', 'price cleared after load change');
  await page.fill('#abPriceIn', '22000'); await page.press('#abPriceIn', 'Enter');
  eq(await page.locator('#sumItems .item').count(), 1, 'Enter in the price box adds the item');
  // twin row with FRP frame: wording follows the frame
  await page.click('[data-size="s900t"]');
  eq(await page.getAttribute('[data-frame="ms"]', 'aria-pressed'), 'true', 'twin defaults to MS frame (list price)');
  ok((await page.textContent('#abPrice')).startsWith('₹22,635'));
  await page.click('[data-frame="frp"]'); await page.fill('#abPriceIn', '24000'); await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  ok(M.groups.flatMap(g => g.items).some(x => x.wording.endsWith('2 covers with single FRP frame')), 'FRP twin wording');
  // blank serial: reference and file name agree on 001
  await page.fill('#f_company', 'Serial Co');
  await page.click('#moreBox summary'); await page.fill('#f_serial', '');
  ok((await page.textContent('#hdrRef')).includes('/001/'));
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  eq(dl.suggestedFilename(), 'QTN_001_Serial_Co.xlsx');
  eq(await page.inputValue('#f_serial'), '2');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: custom multi-cover manhole cover from the picker', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="custom"]');
  await page.click('[data-kind="multi"]');
  ok(await page.isVisible('#multiWrap')); ok(await page.isHidden('#chamberWrap'));
  eq(await page.getAttribute('[data-frame="ms"]', 'aria-pressed'), 'true', 'MS frame standard');
  eq(await page.locator('#loadGrid [data-load="-1"]').count(), 0, 'load class required for a manhole cover');
  await page.fill('#mL', '2400'); await page.fill('#mW', '900'); await page.fill('#mN', '25');
  eq(await page.textContent('#abAdd'), 'Covers: 2 to 20');
  await page.fill('#mN', '4'); await page.click('[data-load="3"]');
  ok(await page.isDisabled('#abAdd'), 'needs a price');
  await page.fill('#abPriceIn', '70000');
  eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹70,000');
  ok((await page.textContent('#abSpec')).includes('2400 × 900 mm, 4 covers, C250'));
  await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups[0].title, '‘THERMODRAIN’ FRP/GRP MULTIPLE MANHOLE COVER WITH MS FRAME');
  eq(M.groups[0].items[0].wording, '2400mm X 900mm, 4 covers with single MS frame');
  // switching back to chamber keeps the chamber fields
  await page.click('[data-kind="chamber"]'); ok(await page.isVisible('#chamberWrap'));
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.locator('#sumItems .item').count(), 1, 'multi-cover item survives a reload');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: drain channel and grating from the picker', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="custom"]');
  await page.click('[data-kind="channel"]');
  ok(await page.isVisible('#channelWrap')); ok(await page.isHidden('#chamberWrap')); ok(await page.isHidden('#frameWrap'), 'no frame choice for a channel');
  // a listed size is priced from the drain channel price list (w.e.f. 28.10.2026)
  ok(await page.isHidden('#abManual')); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹20,180', '326 W × 300 Ht × 1000 Lt, D400');
  await page.click('[data-chsize="128x155x1000"]'); await page.click('[data-load="3"]'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹9,590');
  await page.click('[data-grate="slit"]'); ok((await page.textContent('#chRate')).includes('= ₹10,225 per piece'), await page.textContent('#chRate'));
  await page.click('[data-grate="with"]');
  // any other size needs a typed price
  await page.fill('#chL', '1000'); await page.fill('#chW', '300'); await page.fill('#chH', '');
  eq(await page.textContent('#abAdd'), 'Enter W, Ht and Lt');
  await page.fill('#chH', '300'); await page.click('[data-load="4"]');
  ok(await page.isDisabled('#abAdd'), 'needs a price');
  await page.fill('#abPriceIn', '8500'); await page.fill('#abQty', '10'); await page.dispatchEvent('#abQty', 'change');
  eq(await page.textContent('#abAdd'), 'Add 10 to quote, ₹85,000');
  await page.click('#abAdd');
  eq(await page.inputValue('#abQty'), '1', 'qty resets');
  await page.click('[data-grate="without"]'); await page.fill('#abPriceIn', '6000'); await page.click('#abAdd');
  await page.click('[data-kind="grating"]');
  ok(await page.isVisible('#gratingWrap')); ok(await page.isVisible('#frameWrap'));
  eq(await page.getAttribute('[data-frame="none"]', 'aria-pressed'), 'true', 'gratings default to without frame');
  ok((await page.textContent('#gTeeth')).startsWith('Close teeth'), 'default size is close teeth');
  await page.fill('#gL', '1200'); await page.fill('#gW', '600'); await page.fill('#gT', '50'); await page.click('[data-load="3"]');
  ok((await page.textContent('#gTeeth')).includes('Nearest close-teeth sizes: width 564 or 604'), await page.textContent('#gTeeth'));
  await page.fill('#abPriceIn', '6500'); await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups.map(g => g.title).join(' | '), '‘THERMODRAIN’ FRP DRAIN CHANNEL WITH GRATING | ‘THERMODRAIN’ FRP DRAIN CHANNEL WITHOUT GRATING | ‘THERMODRAIN’ FRP GRATINGS');
  eq(M.groups[0].items[0].wording, '300mm (W) X 300mm (Ht) X 1000mm (Lt), with FRP grating');
  eq(M.groups[2].items[0].wording, '600mm W X 1200mm L x 50mm ht, open teeth');
  eq(M.totals.sub, 85000 + 6000 + 6500);
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.locator('#sumItems .item').count(), 3, 'items survive a reload');
  eq(await page.getAttribute('[data-kind="grating"]', 'aria-pressed'), 'true', 'picker remembers the kind');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: grating priced per m² and L angle per metre from the picker', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="custom"]'); await page.click('[data-kind="grating"]');
  await page.fill('#gL', '1200'); await page.fill('#gW', '604'); await page.fill('#gT', '30');
  ok(await page.isHidden('#abManual'), 'no typed price for a listed grating');
  ok((await page.textContent('#gRate')).includes('× ₹8,475/m² (30 mm ht rate) = ₹6,142.68 + ₹200 per piece (other regions) = ₹6,342.68 per piece'), await page.textContent('#gRate'));
  eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹6,342.68');
  await page.click('[data-region="mumbai"]'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹6,242.68', 'Mumbai +100'); await page.click('[data-region="other"]');
  await page.click('[data-plate="1"]');
  ok((await page.textContent('#gRate')).includes('₹11,690/m²'));
  await page.click('#abAdd');
  // 38 mm is priced at the 40 mm rate, no typing needed
  await page.click('[data-plate="0"]'); await page.fill('#gL', '1000'); await page.fill('#gW', '502'); await page.fill('#gT', '38');
  ok(await page.isHidden('#abManual'), '38 mm priced from the list');
  ok((await page.textContent('#gRate')).includes('× ₹10,545/m² (40 mm ht rate, used for 38 mm) = ₹5,293.59 + ₹200 per piece (other regions) = ₹5,493.59 per piece'), await page.textContent('#gRate'));
  await page.fill('#gT', '50'); ok(await page.isVisible('#abManual'), 'above 40 mm needs a price');
  ok((await page.textContent('#frameHint')).startsWith('The price list goes up to 40 mm height'), await page.textContent('#frameHint'));
  // a typed rate per m² works out the price per piece, and follows the size
  await page.fill('#gT', '50');
  ok(await page.isVisible('#abRateWrap'));
  await page.fill('#abRateIn', '9000');
  eq(await page.inputValue('#abPriceIn'), '4518', '0.502 m² × 9000'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹4,518');
  await page.fill('#gW', '525'); eq(await page.inputValue('#abPriceIn'), '4725', 'price follows the size');
  // one click back to a listed height
  await page.click('[data-ht="40"]'); ok(await page.isHidden('#abManual')); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹5,736.13');
  await page.fill('#gL', '1200'); await page.fill('#gW', '604'); await page.click('[data-plate="1"]');
  await page.fill('#gT', '40'); await page.click('[data-plate="0"]');
  await page.click('[data-frame="ms"]'); ok(await page.isVisible('#abManual'), 'a frame needs a price');
  await page.click('[data-frame="none"]');
  await page.click('[data-kind="angle"]');
  ok(await page.isVisible('#angleWrap')); ok(await page.isHidden('#frameWrap')); ok(await page.isHidden('#loadWrap'), 'no load class for an L angle');
  await page.click('[data-sec="45x45x4"]'); await page.fill('#aL', '3000');
  ok((await page.textContent('#aRate')).includes('3 m × ₹680/m = ₹2,040 per piece'), await page.textContent('#aRate'));
  await page.fill('#abQty', '10'); await page.dispatchEvent('#abQty', 'change');
  eq(await page.textContent('#abAdd'), 'Add 10 to quote, ₹20,400');
  await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups.map(g => g.title).join(' | '), '‘THERMODRAIN’ FRP GRATINGS WITH CHEQUERED PLATE | ‘THERMODRAIN’ FRP ‘L’ ANGLE');
  eq(M.groups[1].items[0].wording, '45mm X 45mm X 4mm thk, 3000mm long'); eq(M.groups[1].items[0].load, '-');
  eq(M.totals.sub, 8672.91 + 20400);
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  eq(await page.locator('#sumItems .item').count(), 2, 'items survive a reload');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: multi-cover priced from the solid top list (+10% for 2 covers, +30% for more)', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="custom"]'); await page.click('[data-kind="multi"]');
  await page.fill('#mL', '1200'); await page.fill('#mW', '600'); await page.fill('#mN', '2'); await page.click('[data-load="2"]');
  ok(await page.isHidden('#abManual'), 'no typed price needed');
  ok((await page.textContent('#mRate')).includes('₹26,965 + 10% (2 covers, MS frame) = ₹29,661.50'), await page.textContent('#mRate'));
  await page.fill('#mN', '3'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹35,054.50');
  await page.click('[data-frame="frp"]'); eq(await page.textContent('#abAdd'), 'Add 1 to quote, ₹35,054.50', '3 covers: +30% with FRP frame too');
  await page.fill('#mN', '2'); ok(await page.isVisible('#abManual'), '2 covers with FRP frame need a typed price');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: fuel station covers in the picker (C250 / D400 only, CIC sizes)', async () => {
  const { ctx, page } = await newPage();
  await page.click('[data-prod="fuel"]');
  eq(await page.getAttribute('[data-load="3"]', 'aria-pressed'), 'true', 'starts on C250');
  for (const l of [0, 1, 2, 5]) ok(await page.isDisabled(`[data-load="${l}"]`), 'load ' + l + ' not offered');
  await page.click('[data-shape="Square"]'); await page.click('[data-size="s900cic"]');
  ok((await page.textContent('[data-size="s900cic"]')).includes('200 inner dia (CIC)'));
  await page.click('[data-load="4"]');
  ok((await page.textContent('#abPrice')).startsWith('₹81,095'));
  ok((await page.textContent('#abSpec')).includes('model 900*900 (A&W.C) CIC, 90 kg'));
  await page.click('#abAdd');
  const M = await page.evaluate(() => window.__tdApp.model());
  eq(M.groups[0].items[0].price, 81095);
  eq(M.groups[0].items[0].wording, '900mm X 900mm with 200mm inner dia (cover in cover), Model 900*900 (A&W.C) CIC, cover weight 90 kg');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI: company name suggests saved customers while typing; download records the quote', async () => {
  const { ctx, page } = await newPage();
  await page.evaluate(() => localStorage.setItem('td_customers', JSON.stringify([
    { company: 'Brigade Infra', address: 'No. 29, Brigade Road', city: 'Bengaluru', cityCode: 'BGLR', contact: 'Mr Rao', mobile: '98450 00001', email: 'rao@brigade.example' },
    { company: 'Prestige Estates', city: 'Mysuru', cityCode: 'MYS', contact: 'Ms Iyer' },
    { company: 'Indian Oil Corporation', city: 'Mumbai', cityCode: 'BOM', contact: 'Mr Brijesh' }])));
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  await page.focus('#f_company');
  eq(await page.isVisible('#custSuggest'), true, 'empty box shows the list on focus');
  eq(await page.locator('#custSuggest li').count(), 3);
  await page.keyboard.type('bri');
  const opts = await page.locator('#custSuggest li b').allTextContents();
  eq(opts[0], 'Brigade Infra', 'name starting with the text comes first');
  ok(opts.includes('Indian Oil Corporation'), 'also matches the contact person (Brijesh)');
  eq(await page.locator('#custSuggest li:first-child mark').textContent(), 'Bri');
  eq(await page.getAttribute('#f_company', 'aria-expanded'), 'true');
  await page.keyboard.press('ArrowDown'); await page.keyboard.press('Enter');
  eq(await page.inputValue('#f_company'), 'Brigade Infra'); eq(await page.inputValue('#f_address'), 'No. 29, Brigade Road');
  eq(await page.inputValue('#f_contact'), 'Mr Rao'); eq(await page.inputValue('#f_cityCode'), 'BGLR');
  ok(await page.isHidden('#custSuggest'), 'list closes after picking');
  // mouse pick
  await page.fill('#f_company', 'pres');
  await page.click('#custSuggest li:first-child');
  eq(await page.inputValue('#f_company'), 'Prestige Estates'); eq(await page.inputValue('#f_city'), 'Mysuru');
  // Escape closes; unknown names show nothing
  await page.fill('#f_company', 'zzz'); ok(await page.isHidden('#custSuggest'));
  await page.fill('#f_company', 'Ind'); ok(await page.isVisible('#custSuggest')); await page.keyboard.press('Escape'); ok(await page.isHidden('#custSuggest'));
  // download records the quotation against the customer
  await page.fill('#f_company', 'Brig'); await page.click('#custSuggest li:first-child');
  await typeLines(page, ['solid top 600x600 b125 qty 2']); await page.keyboard.press('Enter');
  await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  const rec = await page.evaluate(() => JSON.parse(localStorage.getItem('td_customers')).find(c => c.company === 'Brigade Infra'));
  eq(rec.quotes, 1); ok(/^THERMODRAIN\/QTN\/TP1-BGLR\/001\//.test(rec.lastRef), rec.lastRef); eq(rec.address, 'No. 29, Brigade Road');
  await page.fill('#f_company', 'Brig');
  ok((await page.textContent('#custSuggest li:first-child small')).includes('last quote 001'), 'suggestion shows the last quotation');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI 11a: 360 px wide, no horizontal scroll (empty, with items, picker on gully)', async () => {
  const { ctx, page } = await newPage({ viewport: { width: 360, height: 780 } });
  const sw = () => page.evaluate(() => Math.max(document.documentElement.scrollWidth, document.body.scrollWidth));
  eq(await sw(), 360, 'empty');
  await typeLines(page, [...FOUR, 'solid 777x777 b125 a very long line that goes on and on without stopping qty 1']); await page.keyboard.press('Enter');
  await page.click('[data-prod="gully"]');
  await page.click('#sumItems details summary');
  eq(await sw(), 360, 'with items');
  ok(await page.isVisible('#mbar'), 'mobile bar visible');
  eq(await page.textContent('#mTotal'), '₹3,45,858.00');
  await page.screenshot({ path: path.join(OUT, 'ui-360.png'), fullPage: true });
  await page.click('#btnPreview'); eq(await sw(), 360, 'preview open');
  await page.screenshot({ path: path.join(OUT, 'ui-360-preview.png') });
  await ctx.close();
});

await test('UI 11b: works with localStorage blocked', async () => {
  const { ctx, page } = await newPage({ blockStorage: true, keepStorage: true });
  await typeLines(page, FOUR); await page.keyboard.press('Enter');
  eq(await page.locator('#sumItems .item').count(), 4);
  await page.fill('#f_company', 'No Storage Ltd');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#btnDownload')]);
  eq(dl.suggestedFilename(), 'QTN_001_No_Storage_Ltd.xlsx');
  eq(page.errors.length, 0, page.errors.join());
  await ctx.close();
});

await test('UI 11c: stays white and blue in dark mode', async () => {
  const { ctx, page } = await newPage({ colorScheme: 'dark' });
  const c = await page.evaluate(() => ({
    body: getComputedStyle(document.body).backgroundColor, card: getComputedStyle(document.querySelector('.card')).backgroundColor,
    header: getComputedStyle(document.querySelector('.top')).backgroundColor, text: getComputedStyle(document.body).color,
    input: getComputedStyle(document.querySelector('#f_company')).backgroundColor }));
  eq(c.body, 'rgb(244, 247, 252)'); eq(c.card, 'rgb(255, 255, 255)'); eq(c.header, 'rgb(44, 68, 116)');
  eq(c.text, 'rgb(27, 42, 74)'); eq(c.input, 'rgb(255, 255, 255)');
  await ctx.close();
});

await test('UI: accessibility basics (labels, aria-pressed, focus ring)', async () => {
  const { ctx, page } = await newPage();
  const unlabeled = await page.evaluate(() => [...document.querySelectorAll('input,select,textarea')].filter(el => el.type !== 'hidden' && !el.labels?.length && !el.getAttribute('aria-label')).map(el => el.id || el.outerHTML.slice(0, 60)));
  eq(unlabeled.length, 0, unlabeled.join());
  eq(await page.locator('#prodGrid button[aria-pressed]').count(), 8);
  await page.focus('[data-prod="aw"]'); await page.keyboard.press('Enter');
  eq(await page.getAttribute('[data-prod="aw"]', 'aria-pressed'), 'true');
  eq(await page.evaluate(() => document.activeElement.dataset.prod), 'aw', 'focus kept after re-render');
  await page.keyboard.press('Tab');
  const outline = await page.evaluate(() => getComputedStyle(document.activeElement).outlineStyle);
  eq(outline, 'solid');
  await ctx.close();
});

await browser.close();
console.log(results.join('\n'));
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
