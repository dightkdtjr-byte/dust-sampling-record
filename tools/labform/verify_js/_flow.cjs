// 측정 흐름 시험(flow_*.cjs) 공통 도구: LABVAULT.html 을 OPFS 가짜 공유 폴더로 띄움. 인자 = LABVAULT.html 경로
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
const LV = process.argv[2] || require('path').join(__dirname, '..', 'work', 'LABVAULT.html');
exports.PERMIT = (site = '가람산업(주)') => ({ id: 'x', site, permitNo: '1', periods: [], stacks: [
  { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] },
  { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }] });
exports.start = async (opt = {}) => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(LV).pipe(r); }).listen(0);
  const url = `http://localhost:${srv.address().port}/`;
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: +process.env.DSF || 1 });
  const T = { b, ctx, srv, url, errs: [], dialogs: [] };
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  T.newPage = async (wipe) => { const p = await ctx.newPage(); p.on('pageerror', e => T.errs.push(String(e))); p.on('dialog', d => { T.dialogs.push(d.message().slice(0, 600)); (T.onDialog ? T.onDialog(d) : d.accept('시험자')); });
    await p.goto(url); await p.waitForLoadState('load'); await p.waitForTimeout(2500);
    if (wipe) { await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); sessionStorage.clear(); const ds = await indexedDB.databases(); for (const d of ds) indexedDB.deleteDatabase(d.name); }); await p.reload(); await p.waitForSelector('#vault'); }
    if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500); return p; };
  T.go = async (p, h) => { await p.evaluate(h => { location.hash = h; }, h); await p.waitForTimeout(1200); };
  T.lf = async (p) => { let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); } return f; };
  T.rep = async (p) => { let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => typeof window.__inboxState === 'function' && window.__inboxState().ready).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); } return f; };
  // 서버(OPFS) 실제 폴더 나무: 깊이 제한
  T.tree = async (p, depth = 3) => p.evaluate(async (depth) => { const out = []; const walk = async (d, pre, lv) => { const es = []; for await (const [n, x] of d.entries()) es.push([n, x]); es.sort((a, b) => a[0] < b[0] ? -1 : 1); for (const [n, x] of es) { if (/^_/.test(n) && lv === 0) continue; out.push(pre + n + (x.kind === 'directory' ? '/' : '')); if (x.kind === 'directory' && lv < depth && !/^_/.test(n)) await walk(x, pre + n + '/', lv + 1); } }; await walk(await navigator.storage.getDirectory(), '', 0); return out; }, depth);
  T.dirs = async (p) => (await T.tree(p, 1)).filter(x => /^\d{4}\/(?:\d+\. |채취 |분석 전 )[^/]*\/$/.test(x)).map(x => x.split('/')[1]);
  T.idle = async (f, ms = 20000) => { const t0 = Date.now(); await f.waitForTimeout(300); while (Date.now() - t0 < ms) { const s = await f.evaluate(() => ({ b: SHV.busy, p: SHV.pending })).catch(() => ({})); if (!s.b && !s.p) { await f.waitForTimeout(400); const s2 = await f.evaluate(() => ({ b: SHV.busy, p: SHV.pending })); if (!s2.b && !s2.p) return true; } await f.waitForTimeout(300); } return false; };
  // 허가증 → 배출구 고르기 → 기본정보 → 만들기
  T.make = async (p, f, { P, stacks = ['#1', '#2'], repno = { '#1': 'MAMO-2026-37' }, sample } = {}) => {
    await f.evaluate(P => { window.__labTest.setPermit(P); }, P || exports.PERMIT()); await p.waitForTimeout(500);
    for (const c of stacks) { await f.click(`.pmc-pick[data-rd-stack="${c}"]`); await p.waitForTimeout(400); }
    await f.click('#rdStepNext'); await p.waitForTimeout(400);
    for (const c of stacks) { if (stacks.length > 1) { await f.click(`.ri-st [data-rd-use="${c}"]`); await p.waitForTimeout(600); }
      if (sample) await T.day(f, sample);
      if (repno[c]) { await f.fill('#ip-repno', repno[c]); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300); } }
    await f.click('#rdInfoSave');
    for (let i = 0; i < 120; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || '').catch(() => ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); }
    await T.idle(f); };
  T.day = async (f, v) => { await f.evaluate(v => { if (document.activeElement) document.activeElement.blur(); return rdSetMeta(RD.cur, { sample: v }); }, v); await f.waitForTimeout(400); };   // 채취일 (기본정보에 칸이 없음)
  T.setInfo = async (f, id, v) => { if (id === 'ip-sample') return T.day(f, v); await f.fill('#' + id, v); await f.dispatchEvent('#' + id, 'input'); await f.dispatchEvent('#' + id, 'change'); await f.waitForTimeout(400); };
  T.quick = async (f, code, frag, v, nth = 0) => { const loc = f.locator(`[data-rd-o="${code}"] .rv-r`, { hasText: frag }).locator('input[data-rd-q]').nth(nth); await loc.fill(v); await loc.press('Tab'); await f.waitForTimeout(900); };
  T.close = async () => { await b.close(); srv.close(); };
  return T;
};
exports.report = (name) => { const ok = [], bad = []; return { chk: (c, l, d) => { (c ? ok : bad).push(l + ' · ' + JSON.stringify(d === undefined ? '' : d).slice(0, 700)); }, done: () => { for (const l of ok) console.log('  OK  ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log(`${name}: ${ok.length}/${ok.length + bad.length}`); } }; };
