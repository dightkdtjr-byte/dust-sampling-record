const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const html = process.argv[2], out = process.argv[3], W = +(process.argv[4] || 1440), Hh = +(process.argv[5] || 900);
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: W, height: Hh } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(url); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
  const go = async h => { await p.evaluate(h => { location.hash = h; }, h); await p.waitForTimeout(1200); };
  await go('#work'); let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
  await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('.pmc-pick[data-rd-stack="#2"]'); await p.waitForTimeout(300); await f.click('#rdStepNext'); await p.waitForTimeout(300);
  await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(500); await f.fill('#ip-repno', 'MAMO-2026-29'); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300);
  const sticky = await f.evaluate(() => { location; return true; });
  await f.click('#rdInfoSave');
  await p.waitForTimeout(9000); await p.screenshot({ path: process.argv[3] + '_in.png', fullPage: false });
  const hh = await f.evaluate(() => document.documentElement.scrollHeight); await p.setViewportSize({ width: 1440, height: Math.min(4000, hh + 80) }); await p.waitForTimeout(800); await p.screenshot({ path: process.argv[3] + '_in_full.png' });
  await b.close(); try { srv.close(); } catch (e) {} process.exit(0);
})();
