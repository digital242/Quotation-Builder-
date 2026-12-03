// Parser, pricing, reference and Excel tests. Run: node tests/run-tests.mjs
// Excel layout is checked by re-reading the file with ExcelJS, then printed to
// PDF with LibreOffice (if installed) to prove it fits one A4 page and that the
// H-column formulas recalculate.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import { loadCore, ROOT } from './core.mjs';

const require = createRequire(import.meta.url);
const ExcelJS = require('exceljs');
const TD = loadCore();
const OUT = path.join(ROOT, 'tests', 'out');
fs.mkdirSync(OUT, { recursive: true });

let pass = 0, fail = 0;
const results = [];
async function test(name, fn) {
  try { await fn(); pass++; results.push('PASS  ' + name); }
  catch (e) { fail++; results.push('FAIL  ' + name + '\n      ' + (e && e.message || e)); }
}
function eq(a, b, msg) { if (a !== b) throw new Error((msg ? msg + ': ' : '') + 'expected ' + JSON.stringify(b) + ', got ' + JSON.stringify(a)); }
function ok(c, msg) { if (!c) throw new Error(msg || 'assertion failed'); }
const cellText = v => v && v.richText ? v.richText.map(r => r.text).join('') : v;
const near = (a, b, msg) => { if (Math.abs(a - b) > 0.005) throw new Error((msg || '') + ` expected ${b}, got ${a}`); };

/* Mirror of the UI's merge logic: same product+frame+size+load adds qty. */
function addAll(items, lines) {
  const bad = [];
  for (const l of lines) {
    const r = TD.parseLine(l);
    if (!r.ok) { bad.push(r); continue; }
    const ex = items.find(x => TD.itemKey(x) === TD.itemKey(r.item));
    if (ex) ex.qty += r.item.qty; else items.push({ ...r.item });
  }
  return bad;
}
const FIELDS = { company: 'Acme Infra Pvt Ltd', city: 'Bengaluru', cityCode: 'BGLR', contact: 'Mr. Rao', mobile: '9876543210',
  email: 'rao@acme.example', site: 'Whitefield metro depot', enqBy: 'Email', enqDate: '2026-09-20', serial: 25, qdate: '2026-09-24',
  delivery: '3-4 weeks from PO', validity: '30 days' };

/* ---------------- 1. The four-line paste ---------------- */
const FOUR = [
  'solid top cover 600x600 B125 Qnty 4',
  'Solid top cover 1000x1000 D400 quantity 2',
  'Water gully cover 395x990 5 tons quantity 2',
  'recess cover 900x600 5-ton quantity 4'
];
await test('1. four pasted lines add 4 items at the right prices', () => {
  const rs = FOUR.map(l => TD.parseLine(l));
  rs.forEach((r, i) => ok(r.ok, 'line ' + (i + 1) + ' failed: ' + r.error));
  // price lists w.e.f. 28.10.2026
  const exp = [['solid', 's600', 2, 'frp', 4, 13485, 53940], ['solid', 's1000', 4, 'frp', 2, 75490, 150980],
    ['gully', 'r335x930', 1, 'without', 2, 4590, 9180], ['recess', 'r900x600', 1, 'frp', 4, 19750, 79000]];
  rs.forEach((r, i) => {
    const [prod, id, load, frame, qty, price, amt] = exp[i];
    eq(r.item.prod, prod); eq(r.item.id, id); eq(r.item.load, load); eq(r.item.frame, frame); eq(r.item.qty, qty);
    eq(r.price, price); eq(r.amount, amt);
  });
  eq(TD.describeParsed(rs[0]), 'Solid Top MHC, 600 × 600 mm, B125 — 4 nos × ₹13,485 = ₹53,940');
  const t = TD.totals(rs.map(r => r.item), 0, true);
  eq(TD.rupees2(t.sub), '₹2,93,100.00'); eq(TD.rupees2(t.gst), '₹52,758.00'); eq(TD.rupees2(t.grand), '₹3,45,858.00');
  eq(TD.rupees(rs[1].amount), '₹1,50,980');
});
await test('2. air water tight 750x750 c250 3 nos → 3 × ₹30,245 = ₹90,735', () => {
  const r = TD.parseLine('air water tight 750x750 c250 3 nos');
  ok(r.ok, r.error); eq(r.item.prod, 'aw'); eq(r.item.id, 's750'); eq(r.item.load, 3); eq(r.item.qty, 3); eq(r.price, 30245); eq(r.amount, 90735);
});
await test('3. solid 777x777 b125 → not-in-price-list error', () => {
  const r = TD.parseLine('solid 777x777 b125 qty 1');
  ok(!r.ok); eq(r.error, '777 × 777 is not in the Solid Top MHC price list.');
});
await test('4. recess 600x600 e600 → on-request error', () => {
  const r = TD.parseLine('recess 600x600 e600 qty 1');
  ok(!r.ok); eq(r.error, "E600 is on request for this size, so it can't be priced here.");
});
await test('5. gully with frame → ₹7,975 in its own WITH FRAME group', () => {
  const r = TD.parseLine('water gully 395x990 5 ton with frame qty 2');
  ok(r.ok, r.error); eq(r.item.frame, 'with'); eq(r.price, 7975); eq(r.item.qty, 2);
  const items = [];
  addAll(items, ['Water gully cover 395x990 5 tons quantity 2', 'water gully 395x990 5 ton with frame qty 2']);
  const M = TD.buildModel(items, FIELDS, 0, true);
  eq(M.groups.length, 2);
  eq(M.groups[0].title, '‘THERMODRAIN’ FRP WATER GULLY COVER WITHOUT FRAME (with 2 side support & inbuilt beam design)');
  eq(M.groups[1].title, '‘THERMODRAIN’ FRP WATER GULLY COVER WITH FRAME');
  eq(M.groups[1].items[0].price, 7975);
  eq(M.sizeHeader, 'SIZE', 'out-to-out and clear-opening sizes mixed');
  eq(M.groups[0].items[0].wording, '395mm W X 990mm L (out to out)');
  eq(M.groups[1].items[0].wording, '335mm X 930mm', 'with a frame: the clear opening');
  eq(TD.buildModel([items[0]], FIELDS, 0, true).sizeHeader, 'OUT TO OUT SIZE');
  eq(TD.buildModel([items[1]], FIELDS, 0, true).sizeHeader, 'CLEAR OPENING SIZE');
});
await test('6. tank 600 qty 3 → ₹5,925 at 500 KG', () => {
  const r = TD.parseLine('tank 600 qty 3');
  ok(r.ok, r.error); eq(r.item.prod, 'tank'); eq(r.item.id, 'c600'); eq(r.price, 5925); eq(r.item.qty, 3);
  eq(TD.loadPrint('tank', r.item.load), '500 KG');
});
await test('7. same item twice merges into one line', () => {
  const items = [];
  addAll(items, ['solid top 600x600 B125 qty 4', 'manhole cover 600 x 600 mm b 125 2 nos']);
  eq(items.length, 1); eq(items[0].qty, 6);
});
await test('10. reference number + Indian financial year', () => {
  eq(TD.refNo({ series: 'TP1', cityCode: 'BGLR', serial: 25, qdate: '2026-09-24' }), 'THERMODRAIN/QTN/TP1-BGLR/025/2026-27');
  eq(TD.refNo({ series: 'TP1', cityCode: '', serial: 7, qdate: '2027-02-10' }), 'THERMODRAIN/QTN/TP1/007/2026-27');
  eq(TD.fyOf('2027-04-01'), '2027-28'); eq(TD.fyOf('2027-03-31'), '2026-27');
});

/* ---------------- Extra parser coverage ---------------- */
await test('parser: load words, boundaries and 2.5 before 5 T', () => {
  const L = l => TD.parseLine(l);
  eq(L('solid 600x600 2.5 t qty 2').item.load, 0);
  eq(L('solid 600x600 pedestrian').item.load, 0);
  eq(L('solid 600x600 5 mt').item.load, 1);
  eq(L('solid 600x600 light vehicle').item.load, 1);
  eq(L('solid 600x600 2 wheeler').item.load, 1);
  eq(L('solid 600x600 4 wheeler').item.load, 2);
  eq(L('solid 600x600 12.5 t').item.load, 2);
  eq(L('solid 600x600 truck').item.load, 3);
  eq(L('solid 600x600 fire engine').item.load, 4);
  eq(L('solid 600x600 trailor').item.load, 4);
  eq(L('solid 600x600 60 t').item.load, 5);
  eq(L('solid 600x600 for port').item.load, 5);
  const r = L('solid 1500x1500 qty 2');
  ok(!r.ok); eq(r.error, 'Add the load class: 2.5 T, 5 T, B125, C250, D400 or E600.');
  const r2 = L('solid 1500x1500 d400 2'); eq(r2.item.id, 's1500'); eq(r2.item.qty, 2);
});
await test('parser: errors are plain sentences', () => {
  eq(TD.parseLine('600x600 b125').error, 'Name the product: solid top, recess, gully, air & water tight, fuel station, hinged, tank, chamber, multiple cover, drain channel, grating or L angle.');
  eq(TD.parseLine('solid top b125 qty 3').error, 'Add the size, for example 600x600 or 900 dia.');
});
await test('parser: circular, × and *, twin preference, gully out-to-out map', () => {
  const r = TD.parseLine('solid 900 dia D400 qty 1'); eq(r.item.id, 'c900'); eq(r.price, 34830);
  eq(TD.parseLine('solid 600×600 b125').item.id, 's600');
  eq(TD.parseLine('solid 600*450 b125').item.id, 'r600x450');
  eq(TD.parseLine('solid 450x600 b125').item.id, 'r600x450');
  eq(TD.parseLine('solid 900x900 2.5t').item.id, 's900');
  eq(TD.parseLine('gully 342x342 lv').item.id, 's300');
  eq(TD.parseLine('gully 360x360 b125').item.id, 's300');
  eq(TD.parseLine('gully 660 dia b125').item.id, 'c600');
  eq(TD.parseLine('grating cover 515x965 c250').item.id, 'r900x450');
  eq(TD.parseLine('water tight 600 b125').item.prod, 'aw');
  eq(TD.parseLine('hinged 600x600 b125').item.prod, 'hinged');
  eq(TD.parseLine('solid 600 square b125').item.id, 'c600'); // a single number means circular first
  eq(TD.parseLine('solid 675 b125').item.id, 's675');        // falls back to square N×N
});
await test('price-review flags', () => {
  eq(TD.flagFor({ prod: 'gully', id: 's900', load: 4, frame: 'without' }), TD.FLAGS['gully|s900|4|without']);
  eq(TD.flagFor({ prod: 'gully', id: 's900', load: 4, frame: 'with' }), null);
  ok(TD.flagFor({ prod: 'solid', id: 'r900x600', load: 3 }));
  ok(TD.flagFor({ prod: 'recess', id: 'c1000', load: 3 }));
});
await test('price data is untouched (spot checks + null = on request)', () => {
  eq(TD.priceOf('solid', 's1500', 5), 243225);
  eq(TD.priceOf('aw', 's1500', 5), 316190);
  eq(TD.priceOf('recess', 's1500', 5), null);
  eq(TD.priceOf('solid', 's900t', 1), null);
  eq(TD.priceOf('gully', 'c600', 0, 'with'), 9060);
  eq(TD.priceOf('gully', 'c600', 0, 'without'), 7870);
  eq(TD.priceOf('gully', 's900', 4, 'without'), 45910); eq(TD.priceOf('gully', 's900', 4, 'with'), 45705); // as printed
  eq(TD.priceOf('recess', 's1500', 4), 263440); eq(TD.priceOf('hinged', 's600', 5), 37525); eq(TD.priceOf('tank', 'c750', 0), 7540);
  eq(TD.priceOf('tank', 's750', 3), 8225);
});
await test('wording, subject and intro', () => {
  // company QTN format: "450mm X 450mm", "600mm Dia"
  eq(TD.defaultWording({ prod: 'solid', id: 's600', load: 2 }), '600mm X 600mm');
  eq(TD.defaultWording({ prod: 'solid', id: 'c600', load: 2 }), '600mm Dia');
  eq(TD.defaultWording({ prod: 'solid', id: 's900t', load: 0 }), '900mm X 900mm, 2 covers with single MS frame');
  eq(TD.defaultWording({ prod: 'gully', id: 's600', load: 2, frame: 'with' }), '600mm X 600mm');
  eq(TD.defaultWording({ prod: 'gully', id: 'r640x240', load: 3, frame: 'with' }), '640mm X 240mm');
  eq(TD.defaultWording({ prod: 'gully', id: 'c600', load: 2 }), '660mm Dia (out to out)');
  eq(TD.defaultWording({ prod: 'gully', id: 's300', load: 1 }), '342mm X 342mm (out to out)');
  eq(TD.defaultWording({ prod: 'gully', id: 's300', load: 2 }), '360mm X 360mm (out to out)');
  const items = []; addAll(items, FOUR); addAll(items, ['air water tight 750x750 c250 3 nos']);
  eq(TD.autoSubject(items, 'Whitefield metro depot'),
    'OFFER FOR THERMODRAIN FRP SOLID TOP MANHOLE COVER, WATER GULLY COVER, RECESS COVER & AIR & WATER TIGHT COVER FOR WHITEFIELD METRO DEPOT');
  eq(TD.introText({ enqBy: 'Phone call', enqDate: '2026-09-20' }),
    'This is in reference to our telephonic discussion dt.20/09/2026 regarding the above mentioned subject. Kindly find our offer as given below:');
  eq(TD.fmtIN(41312390, 2), '4,13,12,390.00'); eq(TD.rupees2(413123.9), '₹4,13,123.90');
});

await test('transport options: Ex-works / FOB / CIF / Extra', () => {
  eq(TD.transportText({}), 'EX-WORKS PANVEL');
  eq(TD.transportText({ transportMode: 'Ex-works', transportPlace: 'taloja' }), 'EX-WORKS TALOJA');
  eq(TD.transportText({ transportMode: 'FOB', transportPlace: 'Nhava Sheva' }), 'FOB NHAVA SHEVA');
  eq(TD.transportText({ transportMode: 'CIF', transportPlace: 'Jebel Ali' }), 'CIF JEBEL ALI');
  eq(TD.transportText({ transportMode: 'CIF' }), 'CIF');
  eq(TD.transportText({ transportMode: 'Extra', transportPlace: 'x' }), 'EXTRA AT ACTUAL');
});
await test('payment slabs: lines, totals and plain-language problems', () => {
  const f = { paySlabs: [{ pct: 30, stage: 'advance with PO' }, { pct: '70', stage: 'before dispatch' }] };
  eq(TD.paymentLines(f).join(' | '), '30 % ADVANCE WITH PO | 70 % BEFORE DISPATCH');
  eq(TD.slabProblem(f), '');
  eq(TD.paymentLines({}).join(), '100 % ADVANCE');
  eq(TD.slabProblem({ paySlabs: [{ pct: 50, stage: 'ADVANCE' }, { pct: 40, stage: 'ON DELIVERY' }] }), 'Payment slabs add up to 90%. Make them 100%.');
  eq(TD.slabProblem({ paySlabs: [{ pct: 50, stage: 'ADVANCE' }, { pct: 50, stage: '' }] }), 'Every payment slab needs a stage, for example ADVANCE or BEFORE DISPATCH.');
  eq(TD.slabProblem({ paySlabs: [{ pct: 33.33, stage: 'A' }, { pct: 33.33, stage: 'B' }, { pct: 33.34, stage: 'C' }] }), '');
  const M = TD.buildModel([TD.parseLine('tank 600 qty 1').item], { ...FIELDS, transportMode: 'FOB', transportPlace: 'Nhava Sheva', ...f }, 0, true);
  eq(M.terms.find(t => t[0] === 'TRANSPORTATION')[1], 'FOB NHAVA SHEVA');
  eq(M.terms.find(t => t[0] === 'PAYMENTS')[1], '30 % ADVANCE WITH PO\n70 % BEFORE DISPATCH');
  ok(TD.whatsappText(M).includes('PAYMENTS: 30 % ADVANCE WITH PO; 70 % BEFORE DISPATCH'));
});

await test('chambers: fully custom size, finish, load, frame and price', () => {
  const r = TD.parseLine('chamber 1000x1000x600 two sided b125 price 45000 qty 2');
  ok(r.ok, r.error); eq(r.item.prod, 'custom'); eq(r.item.finish, 'double'); eq(r.item.frame, 'ms'); eq(r.price, 45000); eq(r.item.qty, 2);
  eq(TD.defaultWording(r.item), '1000mm L X 1000mm W X 600mm H, two-sided finish');
  eq(TD.itemLoadPrint(r.item), 'B 125');
  eq(TD.parseLine('chamber 1200x900x750 single side d400 rate 52,000 with frp frame').item.frame, 'frp');
  eq(TD.parseLine('chamber 1000x1000 b125 price 4000').error, 'Add the chamber size as length x width x height in mm, for example 1000x1000x600.');
  eq(TD.parseLine('chamber 1000x1000x600 b125').error, 'Add the chamber price per piece, for example price 45000.');
  const nl = TD.parseLine('chamber 800x800x500 price 30000'); ok(nl.ok); eq(TD.itemLoadPrint(nl.item), '-');
  const M = TD.buildModel([r.item], FIELDS, true);
  eq(M.groups[0].title, '‘THERMODRAIN’ FRP CHAMBER WITH MS FRAME');
  eq(M.groups[0].note, null);
  ok(M.subject.startsWith('OFFER FOR THERMODRAIN FRP CHAMBER'), M.subject);
});
await test('frames: FRP is list price; without frame needs a typed price; MS only for multi-cover and chambers', () => {
  const a = TD.parseLine('solid 600x600 b125 qty 2');
  eq(a.item.frame, 'frp'); eq(a.price, 13485);
  eq(TD.parseLine('solid 600x600 b125 ms frame price 15000 qty 2').error, 'MS frame is only for multi-cover manhole covers (2 covers, single frame) and chambers. Use FRP frame or without frame for this cover.');
  eq(TD.allowedFrames('solid', 's600').join(), 'frp,none'); eq(TD.allowedFrames('solid', 's900t').join(), 'ms,frp,none');
  eq(TD.allowedFrames('custom').join(), 'ms,frp,none'); eq(TD.allowedFrames('gully', 's600').join(), 'without,with');
  eq(TD.normFrame('solid', 'ms', 's600'), 'frp', 'old saved MS frame on a single cover falls back to FRP');
  const ms = TD.parseLine('solid 900x900 2.5t ms frame qty 2');
  eq(ms.ok, false, 'MS frame refused on the single 900 cover');
  const msf = TD.parseLine('solid 1000x1000 b125 without frame price 15000 qty 2');
  ok(msf.ok, msf.error); eq(msf.item.frame, 'none'); eq(msf.price, 15000);

  eq(TD.parseLine('solid 600x600 b125 without frame qty 1').error, 'Without frame has no list price for this cover. Add the price per piece, for example price 6500.');
  const none = TD.parseLine('air water tight 600x600 b125 cover only price 9000');
  ok(none.ok, none.error); eq(none.item.frame, 'none');
  // twin rows are listed with an MS frame
  const tw = { prod: 'solid', id: 's900t', load: 0, frame: null, qty: 1 };
  eq(TD.normFrame('solid', null, 's900t'), 'ms'); eq(TD.unitPrice({ ...tw, frame: 'ms' }), 22635); eq(TD.isManual({ ...tw, frame: 'frp' }), true);
  // the typed price never replaces a list price
  eq(TD.parseLine('solid 600x600 b125 price 1 qty 1').price, 13485);
  const M = TD.buildModel([a.item, msf.item, none.item, { ...tw, frame: 'ms' }], FIELDS, true);
  eq(M.groups.map(g => g.title).join(' | '),
    '‘THERMODRAIN’ FRP MANHOLE COVERS WITH FRAME | ‘THERMODRAIN’ FRP MANHOLE COVERS WITHOUT FRAME | ‘THERMODRAIN’ FRP AIR & WATER TIGHT COVERS WITHOUT FRAME (with Gasket press fit type) | ‘THERMODRAIN’ FRP MANHOLE COVERS WITH MS FRAME');
  ok(TD.itemKey(a.item) !== TD.itemKey(msf.item), 'different frames never merge');
});
await test('recess depth prints in the wording and keeps the list price', () => {
  const r = TD.parseLine('recess 600x600 b125 depth 75 qty 2');
  ok(r.ok, r.error); eq(r.item.depth, 75); eq(r.price, 18845);
  eq(TD.defaultWording(r.item), '600mm X 600mm, recess depth 75mm');
  eq(TD.parseLine('recess 600x600 b125 50 mm deep').item.depth, 50);
  eq(TD.depthOf({ prod: 'solid', depth: 75 }), null);
});
await test('per-item discounts and the average discount', () => {
  const items = [{ ...TD.parseLine('solid 600x600 b125 qty 4').item, disc: 10 }, { ...TD.parseLine('recess 900x600 5 ton qty 4').item, disc: 20 }];
  const t = TD.totals(items, true);
  near(t.sub, 53940 + 79000); near(t.disc, 5394 + 15800); eq(t.uniformPct, null);
  near(t.avgPct, (5394 + 15800) / 132940 * 100);
  const M = TD.buildModel(items, FIELDS, true);
  // each line is quoted at its net rate; GST is on the net total, no separate discount row
  eq(M.totalRows.map(r => r.label).join(' | '), 'TOTAL | PLUS GST @ 18% | TOTAL');
  eq(M.priceHdr, 'NET RATE /PC (RS)');
  const rows = M.groups.flatMap(g => g.items);
  eq(rows[0].price, 12136.5); eq(rows[0].list, 13485); eq(rows[0].amount, 48546);
  near(M.totalRows[0].value, 48546 + 79000 * 0.8); near(M.totalRows[1].value, (48546 + 63200) * 0.18);
  eq(TD.buildModel([TD.parseLine('solid 600x600 b125 qty 4').item], FIELDS, true).priceHdr, 'PRICE /PC (RS)', 'no discount: plain price');
  eq(TD.parseLine('solid 600x600 b125 qty 4 10% disc').item.disc, 10);
  eq(TD.parseLine('solid 600x600 b125 qty 4 discount 12.5').item.disc, 12.5);
  eq(TD.netPrice(999.99, 33), 669.99, 'net rate rounded to the paisa');
});
await test('GST and USD never mix: ₹ + GST, ₹ GST extra, or US$ export without GST', () => {
  const items = FOUR.map(l => TD.parseLine(l).item);
  const G = TD.buildModel(items, { ...FIELDS, usdRate: '88.5' }, 'gst');
  eq(G.cur, 'INR'); ok(!G.totalRows.some(r => /US\$|USD/.test(r.label)), 'no USD in a GST quotation');
  ok(!TD.whatsappText(G).includes('US$'), 'no USD in the GST WhatsApp text');
  near(G.totals.grand, 345858);
  const U = TD.buildModel(items, { ...FIELDS, usdRate: '88.5' }, 'usd');
  eq(U.cur, 'USD'); eq(U.totals.gst, 0); eq(U.totals.gstOn, false);
  eq(U.groups.map(g => g.items.map(i => i.price).join('/')).join(' | '), '152.37/852.99 | 51.86 | 223.16');
  near(U.totals.sub, 3311.82); near(U.totals.grand, 3311.82);
  ok(!U.totalRows.some(r => /GST/.test(r.label)), 'no GST rows in an export quotation');
  eq(U.totalRows[U.totalRows.length - 1].label, 'TOTAL (US$)');
  eq(U.priceHdr, 'PRICE /PC (US$)'); eq(U.totalHdr, 'TOTAL PRICE (US$)');
  eq(U.terms[0][1], 'Not applicable (export order, prices in US$)');
  const wa = TD.whatsappText(U);
  ok(wa.includes('*Total in US$ (export, no GST): US$ 3,311.82*') && !wa.includes('₹'), wa);
  eq(TD.buildModel(items, FIELDS, 'usd').usdMissing, true);
  eq(TD.usd2(3560.27), 'US$ 3,560.27');
  const N = TD.buildModel(items, { ...FIELDS, usdRate: '88.5' }, 'nogst');
  eq(N.cur, 'INR'); eq(N.terms[0][1], '18% Extra'); near(N.totals.grand, 293100);
});

await test('multi-cover manhole covers are fully custom (size, covers, frame, load, price)', () => {
  const r = TD.parseLine('multiple manhole cover 1800x900 3 covers b125 price 60000 qty 2');
  ok(r.ok, r.error); eq(r.item.kind, 'multi'); eq(r.item.covers, 3); eq(r.item.frame, 'ms'); eq(r.price, 60000); eq(r.item.qty, 2);
  eq(TD.defaultWording(r.item), '1800mm X 900mm, 3 covers with single MS frame');
  eq(TD.itemLoadPrint(r.item), 'B 125');
  eq(TD.parseLine('multi cover 1800x900 d400 price 90000').item.covers, 2, 'two covers by default');
  eq(TD.parseLine('multiple cover 1800x900 b125').error, 'Add the multi-cover price per piece, for example price 60000.');
  eq(TD.parseLine('multiple cover 1800x900 price 9000').error, 'Add the load class: 2.5 T, 5 T, B125, C250, D400 or E600.');
  eq(TD.parseLine('multiple cover b125 price 9000').error, 'Add the multi-cover size as length x width in mm, for example 1800x900.');
  eq(TD.parseLine('multiple cover 1800x900 25 covers b125 price 9000').error, 'A multi-cover manhole cover has 2 to 20 covers.');
  const f = TD.parseLine('multiple cover 2400x900 4 covers c250 frp frame price 70000 2 nos');
  ok(f.ok, f.error); eq(f.item.frame, 'frp'); eq(f.item.qty, 2); eq(f.item.covers, 4);
  eq(TD.defaultWording(f.item), '2400mm X 900mm, 4 covers with single FRP frame');
  const M = TD.buildModel([r.item, f.item, TD.parseLine('chamber 1000x1000x600 b125 price 45000').item], FIELDS, true);
  eq(M.groups.map(g => g.title).join(' | '), '‘THERMODRAIN’ FRP/GRP MULTIPLE MANHOLE COVER WITH MS FRAME | ‘THERMODRAIN’ FRP/GRP MULTIPLE MANHOLE COVER WITH FRAME | ‘THERMODRAIN’ FRP CHAMBER WITH MS FRAME');
  eq(M.groups[0].note, TD.NOTE_MHC, 'subtitle under the first manhole cover heading'); eq(M.groups[1].note, null, 'not repeated under the next heading');
  eq(M.groups[0].note.split('\n')[1], 'WITH DOUBLE SEAL & CLOSED BOTTOM HIGH-STRENGTH PLASTIC ALLOY/STAINLESS STEEL SOCKET KEYHOLE LIFTING ARRANGEMENT.');
  ok(M.groups[0].note.endsWith('over the years.')); eq(M.groups[2].note, null);
  ok(M.subject.includes('MULTIPLE MANHOLE COVER') && M.subject.includes('CHAMBER'), M.subject);
  ok(TD.itemKey(r.item) !== TD.itemKey({ ...r.item, covers: 4 }), 'different cover counts never merge');
});

await test('fuel station A&W covers: every price, model and weight from the PETROL PUMP price list', () => {
  const sheet = [ // [line, id, price, model, kg]
    // PETROL PUMP price list w.e.f. 28.10.2026
    ['fuel 900 dia c250', 'c900', 51150, '900 (A&W.C)', 68], ['fuel 900 dia d400', 'c900', 56145, '900 (A&W.C)', 72],
    ['fuel 900x900 c250', 's900', 68620, '900*900 (A&W.C)', 85], ['fuel 900x900 d400', 's900', 77355, '900*900 (A&W.C)', 92],
    ['fuel 900 dia x 200 mm inner dia c250', 'c900cic', 54895, '900 (A&W.C) CIC', 65], ['fuel 900 dia cic d400', 'c900cic', 59885, '900 (A&W.C) CIC', 70],
    ['petrol pump 900x900x200mm inner dia c250', 's900cic', 72360, '900*900 (A&W.C) CIC', 81], ['petrol pump 900x900 cover in cover d400', 's900cic', 81095, '900*900 (A&W.C) CIC', 90],
    ['fuel 600x600 c250', 's600', 33685, '600*600 (A&W.C)', 30], ['fuel 600x600 d400', 's600', 36185, '600*600 (A&W.C)', 40]];
  for (const [line, id, price, model, kg] of sheet) {
    const r = TD.parseLine(line + ' qty 2');
    ok(r.ok, line + ': ' + r.error); eq(r.item.prod, 'fuel', line); eq(r.item.id, id, line); eq(r.price, price, line); eq(r.item.qty, 2, line);
    const w = TD.defaultWording(r.item); ok(w.includes('Model ' + model) && w.includes('cover weight ' + kg + ' kg'), w);
    if (id.endsWith('cic')) ok(w.includes('200mm inner dia (cover in cover)'), w);
  }
  eq(TD.parseLine('fuel 900 dia b125').error, 'Fuel station covers are listed for C250 and D400 only.');
  eq(TD.parseLine('fuel 600x600 cic c250').error, '600 × 600 with 200 mm inner dia (CIC) is not in the fuel station price list.');
  for (const l of [0, 1, 2, 5]) eq(TD.priceOf('fuel', 'c900', l), null);
  const M = TD.buildModel([TD.parseLine('fuel 900 dia c250').item], FIELDS, true);
  eq(M.groups[0].title, '‘THERMODRAIN’ GRP/FRP/COMPOSITE AIR & WATER TIGHT COVER FOR FUEL STATION WITH FRAME');
  eq(M.groups[0].note, 'THERMODRAIN fuel station covers (air & water tight) are load tested as per IS 1726 & BS EN 124.');
  ok(M.subject.includes('AIR & WATER TIGHT COVER FOR FUEL STATION'), M.subject);
  eq(TD.parseLine('air water tight 600 b125').item.prod, 'aw', 'ordinary A&W covers unchanged');
});

await test('live checklist: missing details listed, green only when complete and priceable', () => {
  const st = l => TD.checkLine(l).state;
  eq(st(''), 'empty'); eq(st('solid'), 'pending'); eq(st('solid top 600x600 B125'), 'pending');
  eq(TD.checkLine('solid top 600x600 B125').text, 'Still needed: qty.');
  eq(st('solid top 600x600 B125 qty 4'), 'ready');
  eq(st('water gully 395x990 5 ton qty 2'), 'ready'); eq(st('water tank cover 600 qty 3'), 'ready');
  // a single word is not the full product name
  eq(TD.checkLine('solid').text, 'Still needed: full product name (e.g. solid top cover), size, load class, qty.');
  eq(TD.checkLine('solid top').parts[0].done, true);
  eq(TD.checkLine('tank 600 qty 3').text, 'Still needed: full product name (e.g. water tank cover).');
  for (const l of ['gully', 'recess', 'fuel', 'hinge', 'air']) eq(TD.checkLine(l).parts[0].done, false, l);
  for (const l of ['manhole cover', 'mhc', 'water gully', 'gully cover', 'recess cover', 'fuel station', 'petrol pump', 'hinged cover', 'air water tight', 'a&w cover', 'chamber', 'multiple cover'])
    eq(TD.checkLine(l).parts[0].done, true, l);
  eq(TD.checkLine('chamber 1000x1000x600 two sided B125 qty 2').text, 'Still needed: price.');
  eq(st('chamber 1000x1000x600 two sided B125 price 45000 qty 2'), 'ready');
  eq(TD.checkLine('solid top 600x600 b125 without frame qty 2').text, 'Still needed: price.');
  eq(TD.checkLine('multiple cover 1800x900 3 covers b125 qty 2').text, 'Still needed: price.');
  eq(st('fuel station 900 dia d400 qty 2'), 'ready'); eq(st('fuel 900 dia d400 qty 2'), 'pending');
  const b = TD.checkLine('solid top 777x777 b125 qty 1'); eq(b.state, 'blocked'); eq(b.text, '777 × 777 is not in the Solid Top MHC price list.');
  eq(TD.checkLine('solid b125 qty 4').parts.find(p => p.key === 'size').done, false, 'B125 is not mistaken for a size');
});

await test('regressions: sizes are never read as quantities; fuel "x 200" is the CIC model; clean reference', () => {
  const a = TD.parseLine('petrol pump 900x900x200 d400 qty 2'); ok(a.ok, a.error); eq(a.item.id, 's900cic'); eq(a.price, 81095); eq(a.item.qty, 2);
  const b = TD.parseLine('fuel station 900x900x200 d400'); eq(b.item.id, 's900cic'); eq(b.item.qty, 1, '200 is not a quantity');
  const c = TD.parseLine('fuel station 900 dia x 200 c250'); eq(c.item.id, 'c900cic'); eq(c.price, 54895); eq(c.item.qty, 1);
  eq(TD.parseLine('solid top 600x600 b125 4').item.qty, 4);
  eq(TD.parseLine('solid top cover 600x600x200 b125').error, 'Three sizes were given. Use length x width for a cover, or write "chamber" or "drain channel" for length x width x height.');
  eq(TD.refNo({ series: 'tp 1', cityCode: 'b/lr', serial: 25, qdate: '2026-09-24' }), 'THERMODRAIN/QTN/TP1-BLR/025/2026-27');
  eq(TD.refNo({ series: '', cityCode: '', serial: '', qdate: '2027-02-01' }), 'THERMODRAIN/QTN/TP1/001/2026-27');
});

/* ---------------- Excel ---------------- */
async function makeXlsx(name, lines, discount, gst, fields = FIELDS) {
  const items = []; addAll(items, lines);
  const M = discount === undefined ? TD.buildModel(items, fields, gst) : TD.buildModel(items, fields, discount, gst);
  const { wb, totalRowsAt, firstItemRow, lastItemRow, lastRow } = TD.buildWorkbook(ExcelJS, M, {});
  const file = path.join(OUT, name);
  await wb.xlsx.writeFile(file);
  const rb = new ExcelJS.Workbook(); await rb.xlsx.readFile(file);
  return { M, file, ws: rb.getWorksheet('Quotation'), totalRowsAt, firstItemRow, lastItemRow, lastRow };
}
const ALL = [...FOUR, 'air water tight 750x750 c250 3 nos', 'water gully 395x990 5 ton with frame qty 2', 'tank 600 qty 3',
  'hinged 600 b125 qty 1', 'solid 900x900 2.5 t twin qty 1'];

let x48;
await test('8. 48% discount: net rate per item, GST on the net total, formulas and computed results', async () => {
  x48 = await makeXlsx('QTN_discount48.xlsx', FOUR, 48, true);
  const { ws, totalRowsAt: at, firstItemRow: f, lastItemRow: l } = x48;
  eq(Object.keys(at).join(','), 'total,gst,grand');
  eq(at.gst, at.total + 1); eq(at.grand, at.gst + 1);
  const lab = r => ws.getCell('E' + r).value;
  eq(lab(at.total), 'TOTAL'); eq(lab(at.gst), 'PLUS GST @ 18%'); eq(lab(at.grand), 'TOTAL'); ok(ws.getCell('E' + at.total).font.bold && ws.getCell('E' + at.grand).font.bold, 'both TOTAL rows bold');
  let hdr = null; ws.eachRow(row => row.eachCell(c => { if (c.value === 'NET RATE /PC (RS)') hdr = c; })); ok(hdr, 'NET RATE header');
  const H = r => ws.getCell('H' + r).value;
  // independent net total: each list price less 48%, to the paisa, times qty
  let net = 0; for (const ln of FOUR) { const it = TD.parseLine(ln).item; net += Math.round(TD.unitPrice(it) * 52) / 100 * it.qty; }
  ok(net < 293100 * 0.53 && net > 293100 * 0.51, 'net about 52% of 293100');
  eq(H(at.total).formula, `SUM(H${f}:H${l})`); near(H(at.total).result, net);
  eq(H(at.gst).formula, `H${at.total}*18%`); near(H(at.gst).result, Math.round(net * 18) / 100);
  eq(H(at.grand).formula, `H${at.total}+H${at.gst}`); near(H(at.grand).result, Math.round(net * 118) / 100);
  for (let c = 1; c <= 8; c++) ok(!ws.getCell(at.grand, c).fill || ws.getCell(at.grand, c).fill.pattern === 'none', 'no fill, as in the company format');
  ok(!ws.getCell('H' + at.gst).fill || ws.getCell('H' + at.gst).fill.pattern === 'none', 'GST row not yellow');
  eq(ws.getRow(at.grand).height, 20);
  let n = 0;
  for (let r = f; r <= l; r++) { const v = H(r); if (v && v.formula) { n++; eq(v.formula, `G${r}*F${r}`); eq(typeof ws.getCell('G' + r).value, 'number', 'net rate is a plain number, list price not revealed'); near(v.result, ws.getCell('G' + r).value * ws.getCell('F' + r).value); } }
  eq(n, 4);
  eq(ws.getCell('G' + (f + 2)).value, 7012.2, '13485 less 48%'); // title row, note row, then the item
});
await test('Excel: sheet setup (name, A4, fit 1×1, margins, gridlines, widths, print area, fonts)', async () => {
  const { ws, lastRow } = x48;
  eq(ws.name, 'Quotation');
  eq(ws.pageSetup.paperSize, 9); eq(ws.pageSetup.orientation, 'portrait');
  eq(ws.pageSetup.fitToPage, true); eq(ws.pageSetup.fitToWidth, 1); eq(ws.pageSetup.fitToHeight, 1);
  eq(ws.pageSetup.horizontalCentered, true);
  eq(ws.pageSetup.margins.left, 0.45); eq(ws.pageSetup.margins.right, 0.45); eq(ws.pageSetup.margins.top, 0.5); eq(ws.pageSetup.margins.bottom, 0.5);
  eq(ws.views[0].showGridLines, false);
  [10.57, 1.57, 18.71, 29.57, 11.71, 10.29, 12.29, 14].forEach((w, i) => eq(ws.getColumn(i + 1).width, w));
  eq(ws.pageSetup.printArea, 'A1:H' + lastRow);
  ws.eachRow(row => row.eachCell(c => { if (c.value !== null && c.value !== undefined && c.font) { eq(c.font.name, 'Calibri'); eq(c.font.size, 11); } }));
  eq(ws.getCell('A4').value, 'Office address: Raheja Arcade, Off.No.613, Sec – 11, Plot no. 61, CBD Belapur, Navi Mumbai – 400 614.');
  eq(ws.getCell('A6').font.color.argb, 'FF0070C0'); eq(ws.getCell('F6').alignment.horizontal, 'right');
  eq(ws.getRow(7).height, 4); eq(ws.getCell('D7').border.bottom.style, 'medium'); eq(ws.getCell('D7').border.bottom.color.argb, 'FF1F3A68');
  const find = txt => { let hit = null; ws.eachRow((row, rn) => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  const date = find('DATE'); ok(date, 'DATE row');
  const dv = ws.getCell(date.row, 3);
  ok(dv.value instanceof Date, 'date is a real date'); eq(dv.numFmt, 'dd/mm/yyyy'); eq(dv.value.toISOString().slice(0, 10), '2026-09-24');
  eq(ws.getCell(find('OUR REF').row, 3).value, 'THERMODRAIN/QTN/TP1-BGLR/025/2026-27');
  const em = ws.getCell(find('EMAIL ON').row, 3); eq(em.font.underline, true);
  ok(!find('ACME INFRA PVT LTD').font.bold, 'company not bold, as in the format'); ok(find('Bengaluru.')); ok(find('MOB.NO.: 9876543210'));
  eq(ws.getCell(find('KIND ATTN').row, 3).value, 'MR. RAO');
  const sub = find('SUB'); eq(sub.alignment.vertical, 'top'); eq(ws.getCell(sub.row, 3).alignment.vertical, 'top'); eq(ws.getCell(sub.row, 2).alignment.vertical, 'top');
  ok(ws.getCell(sub.row, 3).font.bold);
  ok(find('CLEAR OPENING SIZE') === null, 'mixed quote uses SIZE header'); ok(find('SIZE'));
  const tc = find('TERMS & CONDITIONS'); ok(tc.font.bold);
  eq(find('GST'), null, 'GST is in the totals, not the terms');
  const hsn = find('HSN CODE'); eq(hsn.col, 4); eq(hsn.row, tc.row, 'first term on the heading row'); eq(ws.getCell(hsn.row, 5).value, ': 39259090');
  ok(find('DELIVERY') && find('VALIDITY'));
  ok(!find('PRAVIN SAKPAL').font.bold); ok(find('MARKETING DIRECTOR')); ok(find('M.NO. +91 9619908011'));
  const styles = execFileSync('unzip', ['-p', x48.file, 'xl/styles.xml']).toString().replace(/&gt;/g, '>');
  ok(styles.includes('formatCode="' + TD.NUMFMT + '"'), 'Indian-grouping number format in styles.xml');
  eq(ws.getCell('G' + (x48.firstItemRow + 3)).numFmt, TD.NUMFMT.replace(/\\/g, ''));
});
await test('Excel: CIF transport and 3 payment slabs print on separate lines with enough row height', async () => {
  const slabs = [{ pct: 30, stage: 'ADVANCE WITH PO' }, { pct: 60, stage: 'AGAINST PROFORMA INVOICE BEFORE DISPATCH' }, { pct: 10, stage: 'WITHIN 30 DAYS OF DELIVERY' }];
  const x = await makeXlsx('QTN_slabs.xlsx', FOUR, 0, true, { ...FIELDS, transportMode: 'CIF', transportPlace: 'Jebel Ali', paySlabs: slabs });
  let pay = null, tr = null;
  x.ws.eachRow((row, rn) => { if (row.getCell(4).value === 'PAYMENTS') pay = rn; if (row.getCell(4).value === 'TRANSPORTATION') tr = rn; });
  eq(x.ws.getCell(tr, 5).value, ': CIF JEBEL ALI');
  eq(x.ws.getCell(pay, 5).value, ': 30 % ADVANCE WITH PO\n  60 % AGAINST PROFORMA INVOICE BEFORE DISPATCH\n  10 % WITHIN 30 DAYS OF DELIVERY');
  ok(x.ws.getCell(pay, 5).alignment.wrapText);
  ok(x.ws.getRow(pay).height >= 50, 'payments row height ' + x.ws.getRow(pay).height);
});
await test('Excel: chambers, MS frame, depth, mixed discounts, USD row and address', async () => {
  const lines = ['solid 600x600 b125 qty 4 10% disc', 'recess 600x600 b125 depth 75 qty 2 20% disc', 'chamber 1000x1000x600 two sided b125 price 45000 qty 2',
    'solid 600x600 b125 without frame price 15000 qty 2'];
  const x = await makeXlsx('QTN_new.xlsx', lines, undefined, true, { ...FIELDS, address: 'Plot 12, Peenya Industrial Area, Phase 2', usdRate: '88.5' });
  const ws = x.ws, at = x.totalRowsAt;
  const find = txt => { let hit = null; ws.eachRow(row => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  ok(find('Plot 12, Peenya Industrial Area, Phase 2'), 'address printed as typed');
  ok(find('‘THERMODRAIN’ FRP CHAMBER WITH MS FRAME'), 'chamber group');
  ok(find('‘THERMODRAIN’ FRP MANHOLE COVERS WITHOUT FRAME'), 'without-frame group');
  ok(find('1000mm L X 1000mm W X 600mm H, two-sided finish'), 'chamber wording');
  ok(find('600mm X 600mm, recess depth 75mm'), 'depth wording');
  eq(at.disc, undefined, 'no discount row: lines are at net rate');
  near(ws.getCell('H' + at.total).value.result, 53940 * 0.9 + 37690 * 0.8 + 90000 + 30000);
  ok(find('NET RATE /PC (RS)'), 'net rate header');
  eq(at.usd, undefined, 'no USD row on a GST quotation');
});
await test('drain channel and grating: typed lines, checklist, wording and Excel groups', async () => {
  const ch = TD.parseLine('drain channel 1000x300x300 D400 price 8500 qty 10');
  ok(ch.ok, ch.error); eq(ch.item.kind, 'channel'); eq(ch.item.grate, 'with'); eq(ch.item.h, 300); eq(ch.item.qty, 10); eq(TD.unitPrice(ch.item), 8500);
  eq(TD.defaultWording(ch.item), '300mm (W) X 300mm (Ht) X 1000mm (Lt), with FRP grating', 'longest side is the length');
  const ch2 = TD.parseLine('FRP drain channel without grating 1000x200x250 price 5000 nos 4');
  ok(ch2.ok, ch2.error); eq(ch2.item.grate, 'without'); eq(ch2.item.qty, 4); eq(ch2.item.h, 250);
  const g = TD.parseLine('FRP grating 1000x500 38 mm thick C250 price 6500 qty 3');
  ok(g.ok, g.error); eq(g.item.kind, 'grating'); eq(g.item.h, 38); eq(g.item.load, 3); eq(g.item.frame, 'none');
  eq(TD.defaultWording(g.item), '500mm W X 1000mm L x 38mm ht, open teeth'); eq(TD.itemLoadPrint(g.item), 'C 250');
  eq(TD.itemLoadPrint({ ...g.item, load: 1 }), '5 Ton UDL', 'grating ton loads are UDL, as in the format');
  const g2 = TD.parseLine('grating 1220x3660x50 price 25000 qty 2 ms frame'); ok(g2.ok, g2.error); eq(g2.item.h, 50); eq(g2.item.frame, 'ms');
  eq(TD.parseLine('gully grating 300x300 C250 qty 2').item.prod, 'gully', 'gully grating stays a gully cover');
  eq(TD.parseLine('grating cover 600x600 b125 qty 2').item.prod, 'gully', 'grating cover stays a gully cover');
  ok(/price/.test(TD.parseLine('drain channel 1000x300x300 qty 2').error), 'price needed');
  ok(/width x height x length/.test(TD.parseLine('drain channel 1000x300 price 500 qty 2').error), 'three sizes needed');
  // drain channel price list w.e.f. 28.10.2026
  const dc = l => { const r = TD.parseLine(l); ok(r.ok, l + ': ' + r.error); return r; };
  let d = dc('drain channel 326x300x1000 D400 qty 10'); eq(d.price, 20180); eq(TD.isManual(d.item), false);
  eq(TD.defaultWording(d.item), '326mm (W) X 300mm (Ht) X 1000mm (Lt), with FRP grating');
  eq(dc('drain channel 1000x326x300 d400 qty 1').price, 20180, 'length typed first');
  eq(dc('drain channel 128x155x1000 c250 qty 5').price, 9590); eq(dc('drain channel 167x155x1000 2.5 ton qty 1').price, 8705);
  eq(dc('drain channel 525x300x1000 5 ton qty 1').price, 17280);
  ok(/not priced for C250/.test(TD.parseLine('drain channel 525x300x1000 c250 qty 1').error));
  d = dc('drain channel with slit cover 155x100x950 2.5 ton qty 3'); eq(d.price, 10225); eq(d.item.grate, 'slit');
  eq(TD.defaultWording(d.item), '155mm (W) X 100mm (Ht) X 950mm (Lt), with slit cover');
  eq(TD.groupTitle(TD.groupKey(d.item)), '‘THERMODRAIN’ FRP DRAIN CHANNEL WITH SLIT COVER');
  eq(dc('slit cover drain channel 350x100x1000 2.5 t qty 1').price, 15770);
  ok(/load class: 2.5 T\./.test(TD.parseLine('drain channel slit cover 155x155x950 qty 2').error), TD.parseLine('drain channel slit cover 155x155x950 qty 2').error);
  eq(TD.checkLine('drain channel 326x300x1000 D400 qty 10').state, 'ready', 'no price needed for a listed channel');
  eq(TD.checkLine('drain channel 1000x300x300 price 8500 qty 10').state, 'ready');
  eq(TD.checkLine('channel 1000x300x300 price 8500 qty 10').state, 'pending', '"channel" alone is not the full name');
  eq(TD.checkLine('FRP grating 1000x500 price 6500 qty 3').state, 'ready');
  const x = await makeXlsx('QTN_channel.xlsx', ['drain channel 1000x300x300 D400 price 8500 qty 10', 'drain channel without grating 1000x200x250 price 5000 qty 4',
    'FRP grating 1000x500 38 mm thick C250 price 6500 qty 3', 'solid 600x600 b125 qty 4'], 0, true);
  const find = txt => { let hit = null; x.ws.eachRow(row => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  ok(find('‘THERMODRAIN’ FRP DRAIN CHANNEL WITH GRATING'), 'channel group');
  ok(find('‘THERMODRAIN’ FRP DRAIN CHANNEL WITHOUT GRATING'), 'channel without grating group');
  ok(find('‘THERMODRAIN’ FRP GRATINGS (DIMENSIONAL TOLERANCE IS ± 3mm)'), 'grating heading, tolerance not bold');
  ok(find('500mm W X 1000mm L x 38mm ht, open teeth'), 'grating wording');
  ok(find(TD.NOTE_GRATING), 'grating note');
  near(x.ws.getCell('H' + x.totalRowsAt.total).value.result, 85000 + 20000 + 3 * 5472.5 + 4 * /* 38 mm grating: 0.5 m² at the 40 mm rate 10545, + 200 per piece */ TD.unitPrice(TD.parseLine('solid 600x600 b125 qty 4').item));
});
await test('gratings: close teeth for catalogue sizes (30 / 40 mm high, max 1000 x 2430), open teeth for any other size', async () => {
  eq(TD.CLOSE_TEETH_SIZES.length, 61); eq(TD.CLOSE_TEETH_SIZES[0], 48); eq(TD.CLOSE_TEETH_SIZES[60], 2430);
  for (let i = 1; i < TD.CLOSE_TEETH_SIZES.length; i++) ok(TD.CLOSE_TEETH_SIZES[i] > TD.CLOSE_TEETH_SIZES[i - 1], 'ascending');
  const t = l => { const r = TD.parseLine(l); ok(r.ok, r.error); return TD.teethOf(r.item); };
  eq(t('FRP grating 1200x604 30 mm thick price 6500 qty 3'), 'close');
  eq(t('grating 2430x1001x40 price 9000 qty 1'), 'close', 'largest size');
  eq(t('grating 1000x2430 price 9000 qty 1'), 'close', '1000 mm is the 1001 width');
  eq(t('grating 1200x48x30 price 900 qty 6'), 'close', '2-digit width');
  eq(t('grating 604x1200 price 1 qty 1'), 'close', 'height not stated');
  eq(t('grating 1000x500 price 1 qty 1'), 'open', 'not in the list');
  eq(t('grating 1200x604x50 price 1 qty 1'), 'open', '50 mm high');
  eq(t('grating 2430x1200 price 1 qty 1'), 'open', 'wider than 1000');
  eq(t('grating 2431x1001 price 1 qty 1'), 'open', 'just off the list');
  ok(/width 485 or 525/.test(TD.teethInfo(TD.parseLine('grating 1000x500 price 1 qty 1').item).reason), 'nearest sizes');
  const x = await makeXlsx('QTN_teeth.xlsx', ['FRP grating 1200x604 30 mm thick price 6500 qty 3', 'FRP grating 1000x500 price 4000 qty 2'], 0, true);
  const find = txt => { let hit = null; x.ws.eachRow(row => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  ok(find('604mm W X 1200mm L x 30mm ht, close teeth'), 'close wording');
  ok(find('500mm W X 1000mm L, open teeth'), 'open wording');
});
await test('Excel: manhole cover note is a subtitle under the first manhole cover heading, printed once', async () => {
  const x = await makeXlsx('QTN_note.xlsx', ['solid 600x600 b125 qty 4', 'solid 600x600 b125 without frame price 15000 qty 2', 'air water tight 600x600 c250 qty 1', 'recess 600x600 b125 qty 2'], 0, true);
  const hits = [];
  x.ws.eachRow((row, rn) => { const v = row.getCell(1).value; if (v && v.richText && v.richText[0].text.startsWith('THERMODRAIN manhole covers')) hits.push([rn, v]); });
  eq(hits.length, 1, 'once');
  eq(String(x.ws.getCell(hits[0][0] - 1, 1).value), '‘THERMODRAIN’ FRP MANHOLE COVERS WITH FRAME', 'right under the first heading');
  const rt = hits[0][1].richText;
  eq(rt.length, 3); ok(!rt[0].font.bold); ok(rt[1].font.bold && rt[1].text.includes('WITH DOUBLE SEAL & CLOSED BOTTOM')); ok(!rt[2].font.bold && rt[2].text.includes('The closed keyhole'));
  eq(x.ws.getCell(hits[0][0], 1).alignment.horizontal, 'center');
  let recessNote = 0; x.ws.eachRow(row => row.eachCell(c => { if (c.value === 'THERMODRAIN recess covers are load tested as per BS EN 124 or IS 1726.' && c.address === c.master.address) recessNote++; }));
  eq(recessNote, 1, 'other products keep their own note');
  const M = TD.buildModel([TD.parseLine('air water tight 600x600 c250 qty 1').item], FIELDS, true);
  eq(M.groups[0].note, TD.NOTE_MHC, 'air & water tight covers carry the manhole cover note, as in the format');
});
await test('client data: one row per product, CSV round trip, same quotation replaced, Excel export', async () => {
  const items = []; addAll(items, ['solid 600x600 b125 qty 4 10% disc', 'FRP grating 1001x366x40 5 ton price 3671 qty 235']);
  const M = TD.buildModel(items, { ...FIELDS, address: '' }, 'gst');
  const rows = TD.clientDataRows(M, 'Bengaluru');
  eq(rows.length, 2);
  eq(JSON.stringify(rows[0]), JSON.stringify(['2026-09-24', 'THERMODRAIN/QTN/TP1-BGLR/025/2026-27', 'ACME INFRA PVT LTD', 'BENGALURU', 'Solid Top MHC', '600mm X 600mm', 'B 125', 4, 10, 12136.5, 48546, TD.round2(M.totals.grand), 'INR']));
  eq(rows[1][6], '5 Ton UDL'); eq(rows[1][5], '366mm W X 1001mm L x 40mm ht, close teeth');
  const csv = [TD.CLIENT_DATA_HEAD, ...rows, ['x', 'y', 'Comma, "quoted"\nline']].map(TD.csvLine).join('\r\n');
  const back = TD.parseCsv('\uFEFF' + csv + '\r\n');
  eq(back.length, 4); eq(back[3][2], 'Comma, "quoted"\nline'); eq(back[1][1], rows[0][1]);
  const merged = TD.mergeClientRows(back.slice(0, 3), [[...rows[0]]]);
  eq(merged.length, 2, 'rows of the same quotation replaced'); eq(merged[0][0], 'Date');
  eq(TD.mergeClientRows([], rows).length, 3, 'header added to a new sheet');
  const wb = TD.buildClientDataWorkbook(ExcelJS, [...JSON.parse(JSON.stringify(rows)), ['2026-01-02', 'REF/2', 'ZETA CO', 'PUNE', 'Recess Cover', '600mm X 600mm', 'B 125', 1, 0, 16925, 16925, 19971.5, 'INR']]);
  const file = path.join(OUT, 'client_data.xlsx'); await wb.xlsx.writeFile(file);
  const wb2 = new ExcelJS.Workbook(); await wb2.xlsx.readFile(file); const ws = wb2.getWorksheet('Client data');
  eq(ws.getRow(1).values.slice(1).join('|'), TD.CLIENT_DATA_HEAD.join('|'));
  eq(ws.rowCount, 4); eq(ws.getCell('C2').value, 'ACME INFRA PVT LTD'); eq(ws.getCell('C4').value, 'ZETA CO', 'sorted by client');
  ok(ws.getCell('A2').value instanceof Date); eq(ws.getCell('H2').value, 4); eq(ws.getCell('K2').value, 48546);
  ok(ws.autoFilter, 'filter on the header');
});
await test('gratings per m² and L angle per metre, from the price list w.e.f. 10.08.2026', async () => {
  // the rates exactly as printed
  eq(JSON.stringify(TD.GRATING_RATE_M2), '{"30":8475,"40":10545}');
  eq(JSON.stringify(TD.GRATING_CHQ_RATE_M2), '{"30":11690,"40":13780}');
  eq(JSON.stringify(TD.L_ANGLE_RATE_M), '{"35x35x4":550,"45x45x4":680}');
  const p = l => { const r = TD.parseLine(l); ok(r.ok, l + ': ' + r.error); return r; };
  let r = p('FRP grating 1200x604 30 mm ht qty 3');
  eq(r.price, 6342.68, '1.2 × 0.604 m² × 8475 + 200 per piece (other regions)'); eq(TD.isManual(r.item), false); eq(r.item.qty, 3);
  r = p('grating 1001x366x40 5 ton qty 235'); eq(r.price, Math.round(1.001 * 0.366 * 10545 * 100) / 100 + 200);
  eq(TD.defaultWording(r.item), '366mm W X 1001mm L x 40mm ht, close teeth');
  r = p('grating 1200x604 40mm ht chequered plate qty 2'); eq(r.price, Math.round(1.2 * 0.604 * 13780 * 100) / 100 + 200); eq(r.item.plate, true);
  eq(TD.defaultWording(r.item), '604mm W X 1200mm L x 40mm ht, close teeth, with chequered plate (one side closed)');
  eq(TD.groupTitle(TD.groupKey(r.item)), '‘THERMODRAIN’ FRP GRATINGS WITH CHEQUERED PLATE');
  eq(TD.groupTitleTail(TD.groupKey(r.item)), ' (one side closed) (DIMENSIONAL TOLERANCE IS ± 3mm)');
  eq(p('grating 1200x604 one side closed 30 mm ht qty 1').price, 8672.91, 'one side closed = chequered plate, 30 mm: 0.7248 × 11690 + 200');
  eq(p('grating 1200x604 30mm ht price 1 qty 1').price, 6342.68, 'a typed price never replaces a list price');
  // heights between list heights use the next listed height up
  r = p('grating 1200x604x38 qty 1'); eq(r.price, 7843.02, '38 mm at the 40 mm rate: 0.7248 × 10545 + 200'); eq(TD.rateHeight(r.item), 40);
  eq(TD.defaultWording(r.item), '604mm W X 1200mm L x 38mm ht, open teeth', 'prints the real height');
  eq(p('grating 1200x604x25 qty 1').price, 6342.68, '25 mm at the 30 mm rate');
  eq(p('grating 1000x502x38 qty 1').price, 5493.59, '0.502 × 10545 + 200');
  eq(p('grating 1200x604x38 chequered plate qty 1').price, 10187.74, '38 mm chequered at the 40 mm rate 13780 + 200');
  ok(/up to 40 mm/.test(TD.parseLine('grating 1200x604x50 qty 1').error), 'above 40 mm needs a price');
  eq(p('grating 1200x604x50 price 5000 qty 1').price, 5000);
  ok(/without frame/.test(TD.parseLine('grating 1200x604x30 ms frame qty 1').error), 'a frame needs a price');
  eq(p('grating 1200x604x30 ms frame price 9000 qty 1').price, 9000);
  eq(TD.checkLine('FRP grating 1200x604 30 mm ht qty 3').state, 'ready', 'no price needed for a listed grating');
  // L angle
  r = p('L angle 35x35x4 3000 mm long qty 10'); eq(r.price, 1650); eq(r.item.qty, 10); eq(r.item.l, 3000);
  eq(TD.defaultWording(r.item), '35mm X 35mm X 4mm thk, 3000mm long'); eq(TD.itemLoadPrint(r.item), '-');
  eq(TD.groupTitle(TD.groupKey(r.item)), '‘THERMODRAIN’ FRP ‘L’ ANGLE'); eq(TD.groupNote(TD.groupKey(r.item)), null);
  eq(p('l-angle 45x45 length 2 m qty 5').price, 1360);
  r = p('FRP L angle 45x45x4mm thk 6m long 20 nos'); eq(r.price, 4080); eq(r.item.qty, 20);
  ok(/not in the price list/.test(TD.parseLine('L angle 50x50x5 3000 long qty 2').error));
  eq(p('L angle 50x50x5 3000 long price 900 qty 2').price, 900);
  ok(/length of each piece/.test(TD.parseLine('L angle 35x35x4 qty 2').error));
  eq(TD.checkLine('L angle 35x35x4 3000 mm long qty 10').state, 'ready');
  eq(TD.checkLine('L angle 35x35x4 qty 10').state, 'pending');
  eq(p('chamber 1000x1000x600 two sided b125 price 1 qty 1').item.finish, 'double', 'chamber finish still read');
  const x = await makeXlsx('QTN_angle.xlsx', ['FRP grating 1200x604 30 mm ht qty 3', 'L angle 35x35x4 3000 mm long qty 10'], 0, true);
  const find = txt => { let hit = null; x.ws.eachRow(row => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  ok(find('‘THERMODRAIN’ FRP ‘L’ ANGLE'), 'L angle heading'); ok(find('35mm X 35mm X 4mm thk, 3000mm long'));
  near(x.ws.getCell('H' + x.totalRowsAt.total).value.result, 6342.68 * 3 + 16500);
});
await test('net rate or MRP view: same grand total; MRP shows list prices and a discount row', async () => {
  const lines = ['solid 600x600 b125 qty 4 10% disc', 'recess 900x600 5 ton qty 4 20% disc', 'chamber 1000x1000x600 b125 price 45000 qty 2'];
  const items = []; addAll(items, lines);
  const N = TD.buildModel(items, { ...FIELDS, priceShow: 'net' }, 'gst'), R = TD.buildModel(items, { ...FIELDS, priceShow: 'mrp' }, 'gst');
  eq(N.priceHdr, 'NET RATE /PC (RS)'); eq(R.priceHdr, 'PRICE /PC (RS)');
  eq(R.groups[0].items[0].price, 13485); eq(R.groups[0].items[0].amount, 53940); eq(N.groups[0].items[0].price, 12136.5);
  eq(R.totalRows.map(r => r.label).join(' | '), 'TOTAL | Less Discount (avg. 9.51%) | TOTAL | PLUS GST @ 18% | TOTAL');
  near(R.totalRows[0].value, 53940 + 79000 + 90000); near(R.totalRows[1].value, 5394 + 15800); near(R.totalRows[2].value, 201746);
  near(R.totals.grand, N.totals.grand); near(R.totals.grand, 238060.28);
  const same = items.map(i => ({ ...i, disc: 48 }));
  eq(TD.buildModel(same, { ...FIELDS, priceShow: 'mrp' }, 'gst').totalRows[1].label, 'Less Discount @48%');
  eq(TD.buildModel([TD.parseLine('solid 600x600 b125 qty 4').item], { ...FIELDS, priceShow: 'mrp' }, 'gst').totalRows.length, 3, 'no discount: no discount rows');
  // Excel: discount and after-discount rows are formulas that recalculate
  const M = R; const { wb, totalRowsAt: at } = TD.buildWorkbook(ExcelJS, M, {}); const ws = wb.getWorksheet('Quotation');
  eq(ws.getCell('E' + at.disc).value, 'Less Discount (avg. 9.51%)'); ok(ws.getCell('E' + at.after).font.bold);
  ok(/^H\d+\*10%\+H\d+\*20%$/.test(ws.getCell('H' + at.disc).value.formula), ws.getCell('H' + at.disc).value.formula);
  eq(ws.getCell('H' + at.after).value.formula, 'H' + at.total + '-H' + at.disc);
  eq(ws.getCell('H' + at.gst).value.formula, 'H' + at.after + '*18%');
  let hdr = null; ws.eachRow(row => row.eachCell(c => { if (c.value === 'PRICE /PC (RS)') hdr = c; })); ok(hdr, 'MRP header');
  ok(TD.whatsappText(M).includes('(less 10%)'), 'WhatsApp shows the discount on MRP lines');
});
await test('multi-cover: solid top MRP + 10% for 2 covers (MS frame), + 30% for more than 2', () => {
  const p = l => { const r = TD.parseLine(l); ok(r.ok, l + ': ' + r.error); return r; };
  eq(p('multiple manhole cover 1200x600 b125 qty 2').price, 29661.5, '26965 (1200x600 B125) + 10%');
  eq(p('multi cover 1200x600 3 covers b125 qty 1').price, 35054.5, '26965 + 30%');
  eq(p('multiple cover 1200x1200 4 covers d400 qty 1').price, 142727, '109790 + 30%');
  eq(p('multiple cover 600x1200 b125 qty 1').price, 29661.5, 'either orientation');
  eq(p('multiple cover 900x900 c250 qty 1').price, 41613, '37830 + 10%');
  ok(/price per piece/.test(TD.parseLine('multiple cover 1200x600 b125 frp frame qty 1').error), '2 covers with FRP frame: typed price');
  eq(p('multiple cover 1200x600 3 covers b125 frp frame qty 1').price, 35054.5, 'more than 2 covers: +30% with FRP frame too');
  ok(/price per piece/.test(TD.parseLine('multiple cover 1200x600 3 covers b125 without frame qty 1').error), 'without frame: typed price');
  eq(p('multiple cover 1200x600 b125 frp frame price 30000 qty 1').price, 30000);
  ok(/price per piece/.test(TD.parseLine('multiple cover 1800x900 b125 qty 1').error), 'size not in the list: typed price');
  eq(p('multiple cover 1200x600 b125 price 1 qty 1').price, 29661.5, 'a typed price never replaces the list price');
  eq(TD.checkLine('multiple manhole cover 1200x600 b125 qty 2').state, 'ready', 'no price needed when listed');
});
await test('added sizes: priced, parsed and worded like printed sizes; duplicates refused; removable', () => {
  const T2 = loadCore(); // fresh copy so other tests keep the printed list only
  let r = T2.addListSize({ prod: 'solid', shape: 'Square', a: 650, p: [8000, 8500, 13000, '', 22000, ''] });
  ok(r.ok, r.error); eq(r.id, 's650'); ok(T2.isUserSize('solid', 's650'));
  let l = T2.parseLine('solid top 650x650 b125 qty 3'); ok(l.ok, l.error); eq(l.price, 13000); eq(T2.defaultWording(l.item), '650mm X 650mm');
  ok(/on request/.test(T2.parseLine('solid top 650x650 c250 qty 1').error), 'empty price = on request');
  eq(T2.addListSize({ prod: 'solid', shape: 'Square', a: 600, p: [1] }).error, '600 × 600 mm is already in the Solid Top MHC price list.');
  eq(T2.addListSize({ prod: 'aw', shape: 'Rectangular', a: 450, b: 600, p: [1] }).error, '450 × 600 mm is already in the Air & Water Tight price list.', 'either orientation');
  ok(/at least one price/.test(T2.addListSize({ prod: 'recess', shape: 'Circular', a: 550, p: [] }).error));
  ok(/not a number/.test(T2.addListSize({ prod: 'recess', shape: 'Circular', a: 550, p: ['abc'] }).error));
  ok(/same: pick Square/.test(T2.addListSize({ prod: 'solid', shape: 'Rectangular', a: 700, b: 700, p: [1] }).error));
  r = T2.addListSize({ prod: 'gully', shape: 'Rectangular', a: 700, b: 400, ow: 760, ol: 460, p: [6000, 6500, 7000, 8000, 9000, 99], q: [4000, 4500, 5000, 6000, 7000] });
  ok(r.ok, r.error); eq(r.row[3][5], null, 'no E600 for gully covers');
  l = T2.parseLine('water gully 760x460 c250 qty 2'); eq(l.price, 6000); eq(T2.defaultWording(l.item), '760mm W X 460mm L (out to out)');
  l = T2.parseLine('water gully 700x400 c250 with frame qty 2'); eq(l.price, 8000); eq(T2.defaultWording(l.item), '700mm X 400mm');
  ok(/out-to-out/.test(T2.addListSize({ prod: 'gully', shape: 'Square', a: 350, p: [1] }).error), 'gully needs the out-to-out size');
  ok(T2.addListSize({ prod: 'tank', shape: 'Circular', a: 900, p: [9000] }).ok); eq(T2.parseLine('tank 900 qty 1').price, 9000);
  ok(T2.addListSize({ prod: 'fuel', shape: 'Square', a: 750, p: [1, 1, 1, '45000', '50,000'] }).ok);
  eq(T2.parseLine('fuel station 750x750 d400 qty 1').price, 50000); eq(T2.priceOf('fuel', 's750', 0), null, 'fuel: only C250 / D400');
  eq(T2.removeListSize('solid', 's600'), false, 'printed sizes cannot be removed');
  ok(T2.removeListSize('solid', 's650')); ok(/not in the Solid Top MHC price list/.test(T2.parseLine('solid top 650x650 b125 qty 3').error));
  eq(TD.findRow('solid', 's650'), null, 'the shared copy is untouched');
});
await test('Excel: US$ export quotation has US$ prices, no GST rows, and says GST not applicable', async () => {
  const x = await makeXlsx('QTN_usd.xlsx', [...FOUR, 'chamber 1000x1000x600 two sided b125 price 45000 qty 2'], undefined, 'usd', { ...FIELDS, usdRate: '88.5' });
  const ws = x.ws, at = x.totalRowsAt;
  const find = txt => { let hit = null; ws.eachRow(row => row.eachCell(c => { if (!hit && cellText(c.value) === txt) hit = c; })); return hit; };
  ok(find('PRICE /PC (US$)') && find('TOTAL PRICE (US$)'), 'US$ headers');
  eq(Object.keys(at).join(','), 'total');
  eq(ws.getCell('E' + at.total).value, 'TOTAL (US$)'); ok(ws.getCell('E' + at.total).font.bold);
  near(ws.getCell('H' + at.total).value.result, 3311.82 + 508.47 * 2);
  eq(ws.getCell('G' + (x.firstItemRow + 2)).numFmt, '#,##0.00');
  ok(find(': Not applicable (export order, prices in US$)'), 'GST term');
  let gstRows = 0; ws.eachRow(row => { if (/GST @|INCL\. 18% GST/.test(String(row.getCell(5).value))) gstRows++; }); eq(gstRows, 0);
});
await test('Excel: GST off → last TOTAL is bold+yellow and term says 18% Extra', async () => {
  const x = await makeXlsx('QTN_gst_off.xlsx', FOUR, 0, false);
  const at = x.totalRowsAt; eq(Object.keys(at).join(','), 'total');
  ok(x.ws.getCell('E' + at.total).font.bold);
  let term = null; x.ws.eachRow(row => row.eachCell(c => { if (c.value === ': 18% Extra') term = c; })); ok(term, '18% Extra');
});
await test('Excel: wrapped rows are tall enough (row-height rule)', async () => {
  const x = await makeXlsx('QTN_all.xlsx', ALL, 5, true, { ...FIELDS, site: 'Very long project name for the new integrated multi-modal logistics park at JNPT, Navi Mumbai, Phase II' });
  const ws = x.ws; const W = (a, b) => TD.COLW.slice(a - 1, b).reduce((s, v) => s + v, 0);
  ws.eachRow((row, rn) => {
    row.eachCell(c => {
      if (!c.alignment || !c.alignment.wrapText || typeof c.value !== 'string' || c.isMerged && c.master !== c) return;
      let c2 = c.col; while (c2 < 8 && ws.getCell(rn, c2 + 1).isMerged && ws.getCell(rn, c2 + 1).master.address === c.address) c2++;
      const need = TD.rowHeightFor(c.value, W(c.col, c2), !!(c.font && c.font.bold), 15);
      const hdr = rn === 0; if (hdr) return;
      ok((row.height || 15) * (ws.getCell(rn + 1, c.col).isMerged && ws.getCell(rn + 1, c.col).master.address === c.address ? 2 : 1) >= need - 0.01 || (c.value.length < 20),
        `row ${rn} "${c.value.slice(0, 40)}" height ${row.height} < ${need}`);
    });
  });
});

/* ---------------- LibreOffice: one page + live formulas ---------------- */
function soffice() { for (const p of ['/usr/bin/soffice', '/usr/bin/libreoffice']) if (fs.existsSync(p)) return p; return null; }
const SO = soffice();
function convert(file, fmt, outdir) {
  const profile = 'file://' + path.join(os.tmpdir(), 'td-lo-profile');
  execFileSync(SO, ['-env:UserInstallation=' + profile, '--headless', '--convert-to', fmt, '--outdir', outdir, file], { stdio: 'pipe', timeout: 120000 });
}
await test('9a. LibreOffice prints each generated file on exactly one A4 page', async () => {
  if (!SO) throw new Error('LibreOffice not installed: skipped');
  for (const f of ['QTN_discount48.xlsx', 'QTN_all.xlsx', 'QTN_gst_off.xlsx', 'QTN_slabs.xlsx', 'QTN_new.xlsx', 'QTN_usd.xlsx']) {
    convert(path.join(OUT, f), 'pdf', OUT);
    const info = execFileSync('pdfinfo', [path.join(OUT, f.replace('.xlsx', '.pdf'))]).toString();
    eq(info.match(/Pages:\s+(\d+)/)[1], '1', f + ' pages');
    ok(/Page size:\s+595\.\d* x 841\.89/.test(info), f + ' is A4: ' + info.match(/Page size:.*/)[0]);
  }
});
await test('9b. H-column formulas recalculate after a qty is edited', async () => {
  if (!SO) throw new Error('LibreOffice not installed: skipped');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(x48.file);
  const ws = wb.getWorksheet('Quotation');
  const r = x48.firstItemRow + 2; // first item row (after the group title and note)
  eq(ws.getCell('G' + r).value, 7012.2); // 13485 less 48%
  ws.getCell('F' + r).value = 10; // was 4
  ws.eachRow(row => row.eachCell(c => { if (c.value && c.value.formula) c.value = { formula: c.value.formula }; })); // drop cached results
  const edited = path.join(OUT, 'edited.xlsx'); await wb.xlsx.writeFile(edited);
  convert(edited, 'csv', OUT);
  const csv = fs.readFileSync(path.join(OUT, 'edited.csv'), 'utf8').split('\n').map(l => l.split(','));
  const num = s => +String(s || '').replace(/[^\d.]/g, '');
  const line = csv.find(c => c.some(v => v.includes('600mm X 600mm')));
  ok(line, 'item line in csv');
  const grand = fs.readFileSync(path.join(OUT, 'edited.csv'), 'utf8').split('\n').filter(l => /,TOTAL,/.test(l.replace(/"/g, ''))).pop();
  const before = x48.ws.getCell('H' + x48.totalRowsAt.total).value.result;
  const want = Math.round((before + 6 * 7012.2) * 118) / 100; // 6 more pieces at the net rate, +18%
  const got = +grand.replace(/"/g, '').split(',').filter(Boolean).join('').match(/[\d.]+$/)[0];
  near(got, want, 'grand total recalculated: ' + grand);
});

await test('9c. mixed-discount formulas recalculate in LibreOffice', async () => {
  if (!SO) throw new Error('LibreOffice not installed: skipped');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.readFile(path.join(OUT, 'QTN_new.xlsx'));
  const ws = wb.getWorksheet('Quotation');
  ws.eachRow(row => row.eachCell(c => { if (c.value && c.value.formula) c.value = { formula: c.value.formula }; }));
  const f = path.join(OUT, 'new_nocache.xlsx'); await wb.xlsx.writeFile(f);
  convert(f, 'csv', OUT);
  const csv = fs.readFileSync(path.join(OUT, 'new_nocache.csv'), 'utf8');
  // net 48546 + 30152 + 90000 + 30000 = 198698; gst 35765.64; grand 234463.64
  const val = lbl => (csv.split('\n').find(l => l.includes(lbl)) || '').replace(/"/g, '');
  const num = lbl => +val(lbl).split(',').filter(Boolean).pop().replace(/[^\d.]/g, '');
  const lastTotal = (csv.split('\n').filter(l => /,TOTAL,/.test(l.replace(/"/g, ''))).pop() || '').replace(/"/g, '');
  near(+lastTotal.split(',').filter(Boolean).pop().replace(/[^\d.]/g, ''), 234463.64);
});

console.log(results.join('\n'));
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
