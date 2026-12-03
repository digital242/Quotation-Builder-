// Installable-app tests. Run: node tests/app-tests.mjs
// Serves the site over http (as Netlify does), then checks the manifest and icons, that the
// service worker registers and saves the page, and that the app still opens with the network off.
import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import { createRequire } from 'node:module';
import { ROOT } from './core.mjs';

const require = createRequire(import.meta.url);
const { chromium } = require('playwright');
let pass = 0, fail = 0; const results = [];
async function test(name, fn) { try { await fn(); pass++; results.push('PASS  ' + name); } catch (e) { fail++; results.push('FAIL  ' + name + '\n      ' + String(e && e.stack || e).split('\n').slice(0, 2).join(' ')); } }
const eq = (a, b, m) => { if (a !== b) throw new Error((m ? m + ': ' : '') + 'expected ' + JSON.stringify(b) + ', got ' + JSON.stringify(a)); };
const ok = (c, m) => { if (!c) throw new Error(m || 'assertion failed'); };

const TYPES = { '.html': 'text/html', '.js': 'text/javascript', '.webmanifest': 'application/manifest+json', '.png': 'image/png', '.json': 'application/json' };
const server = http.createServer((req, res) => {
  let p = decodeURIComponent(new URL(req.url, 'http://x').pathname); if (p.endsWith('/')) p += 'index.html';
  const f = path.join(ROOT, p);
  if (!f.startsWith(ROOT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) { res.writeHead(404); return res.end('not found'); }
  res.writeHead(200, { 'Content-Type': TYPES[path.extname(f)] || 'application/octet-stream', 'Cache-Control': 'no-cache' });
  fs.createReadStream(f).pipe(res);
});
await new Promise(r => server.listen(0, '127.0.0.1', r));
const BASE = 'http://127.0.0.1:' + server.address().port + '/';
const pngSize = f => { const b = fs.readFileSync(path.join(ROOT, f)); return [b.readUInt32BE(16), b.readUInt32BE(20)]; };

await test('manifest: name, standalone display, start URL and icons that exist at the stated sizes', async () => {
  const m = JSON.parse(fs.readFileSync(path.join(ROOT, 'manifest.webmanifest'), 'utf8'));
  eq(m.name, 'THERMODRAIN Quotation Builder'); eq(m.short_name, 'TD Quotes'); eq(m.display, 'standalone'); eq(m.start_url, './');
  ok(m.icons.some(i => i.purpose === 'maskable'), 'maskable icon for Android');
  for (const i of m.icons) { const [w, h] = pngSize(i.src); eq(w + 'x' + h, i.sizes, i.src); }
  const html = fs.readFileSync(path.join(ROOT, 'index.html'), 'utf8');
  ok(html.includes('<link rel="manifest" href="manifest.webmanifest">') && html.includes('apple-touch-icon'), 'linked from the page');
  eq(pngSize('icons/apple-touch-icon.png').join('x'), '180x180');
  const sw = fs.readFileSync(path.join(ROOT, 'sw.js'), 'utf8');
  for (const f of sw.match(/'\.\/[^']+'/g).map(s => s.slice(3, -1)).filter(Boolean)) ok(fs.existsSync(path.join(ROOT, f)), 'service worker lists a missing file: ' + f);
});

const browser = await chromium.launch(fs.existsSync(chromium.executablePath()) || !fs.existsSync('/opt/pw-browsers/chromium') ? {} : { executablePath: '/opt/pw-browsers/chromium' });

await test('service worker registers, saves the page, and the app opens with the network off', async () => {
  const ctx = await browser.newContext();
  await ctx.route(/fonts\.(googleapis|gstatic)\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com/, r => r.abort());
  const page = await ctx.newPage(); const errors = []; page.on('pageerror', e => errors.push(e.message));
  await page.goto(BASE); await page.waitForFunction(() => !!window.__tdApp);
  await page.evaluate(() => navigator.serviceWorker.ready);
  const cached = await page.evaluate(async () => { const out = []; for (const k of await caches.keys()) { const c = await caches.open(k); for (const r of await c.keys()) out.push(new URL(r.url).pathname); } return out; });
  ok(cached.includes('/index.html') && cached.includes('/logos/thermodrain-logo.png') && cached.includes('/icons/icon-512.png'), 'saved for offline: ' + cached.join(', '));
  await ctx.setOffline(true);
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp, null, { timeout: 15000 });
  ok((await page.textContent('h1')).includes('Quotation builder'), 'app opens offline');
  await page.fill('#quick', 'solid top 600x600 b125 qty 4'); await page.press('#quick', 'Enter');
  eq(await page.locator('#sumItems .item').count(), 1, 'adding items works offline');
  eq(errors.length, 0, errors.join());
  await ctx.close();
});

await test('a new version on the site is used as soon as there is a connection', async () => {
  const ctx = await browser.newContext();
  await ctx.route(/fonts\.(googleapis|gstatic)\.com|cdn\.jsdelivr\.net|cdnjs\.cloudflare\.com/, r => r.abort());
  const page = await ctx.newPage();
  await page.goto(BASE); await page.waitForFunction(() => !!window.__tdApp); await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  // the page is fetched from the network first (not only from the saved copy)
  let fromNetwork = 0; server.on('request', req => { if (req.url === '/' || req.url === '/index.html') fromNetwork++; });
  await page.reload(); await page.waitForFunction(() => !!window.__tdApp);
  ok(fromNetwork >= 1, 'page requested from the site');
  ok(await page.isHidden('#installBtn'), 'no install button where the browser does not offer installing');
  await ctx.close();
});

await browser.close(); server.close();
console.log(results.join('\n'));
console.log(`\n${pass} passed, ${fail} failed`);
process.exit(fail ? 1 : 0);
