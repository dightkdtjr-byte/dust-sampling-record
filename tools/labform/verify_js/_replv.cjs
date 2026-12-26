const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
// LABVAULT 성적서 공유 시험이 함께 쓰는 도우미 (rep_first · rep_dirty · rep_delete). 공유 폴더 대신 브라우저 안 폴더(OPFS), 값은 모두 합성
let LV = ''; exports.html = f => { LV = f; };
exports.DUST = '시험기록부_먼지.xlsx';
exports.DUSTV = { '계산과정!D3': '0.8521', '계산과정!F3': '24.5', '계산과정!G3': '758.2', '계산과정!H3': '18.4', '계산과정!M3': '9.8',
  '계산과정!A11': '0.4512', '계산과정!B11': '0.4631', '계산과정!D11': '0.4498', '계산과정!E11': '0.4500',
  '계산과정!A12': '0.4620', '계산과정!B12': '0.4735', '계산과정!D12': '0.4577', '계산과정!E12': '0.4578',
  '계산과정!A13': '0.4553', '계산과정!B13': '0.4671', '계산과정!D13': '0.4530', '계산과정!E13': '0.4532' };
exports.start = async () => {
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(LV).pipe(r); }).listen(0);
  const b = await chromium.launch(); return { srv, b, url: `http://localhost:${srv.address().port}/` };
};
// 새 PC (브라우저 컨텍스트). 같은 origin 이라 OPFS(가짜 공유 폴더)는 컨텍스트마다 따로 → 두 PC 시험은 한 컨텍스트 안 두 번 열기로
exports.pc = async (S, who, wipe) => {
  const ctx = await S.b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); const dlg = { accept: true, seen: [] }; p.on('dialog', d => { dlg.seen.push(d.message()); if (d.type() === 'confirm' && !dlg.accept) d.dismiss(); else d.accept(who || '시험자'); });
  await ctx.addInitScript(() => { window.__LABFORM_TEST = true; window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  await p.goto(S.url); await p.waitForSelector('#vault');
  if (wipe) await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.click('#vault [data-vault]'); await p.waitForFunction(() => document.querySelector('.srvline[data-vault]').innerText === '서버 연결됨');
  return { ctx, p, errs, dlg };
};
exports.lab = async (p) => { await p.evaluate(() => { location.hash = '#work'; });
  const A = await (await p.waitForSelector('iframe[title="시험기록부"]', { state: 'attached', timeout: 120000 })).contentFrame();
  await A.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 }); return A; };
exports.setup = async (p, A, P, code, infoX) => {
  await A.evaluate(P => { location.hash = ''; window.__labTest.setPermit(P); }, P); await A.waitForTimeout(500);
  if (!(await A.evaluate(c => RD && RD.stacks.includes(c), code))) await A.click(`[data-rd-stack="${code}"]`);
  await A.waitForTimeout(800);
  await A.evaluate(x => window.__labTest.setInfo(Object.assign(window.__labTest.info(), x)), Object.assign({ client: '견본기관', sample: '2026-11-20', receipt: '2026-11-20', analysis: '2026-11-21' }, infoX || {}));
};
exports.fillDust = async (A, vals) => { const V = Object.assign({}, exports.DUSTV, vals || {});
  await A.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, exports.DUST); await A.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(V); for (const c of cells) await A.fill(`[data-ec="${c}"]`, V[c]);
  await A.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab'); };
exports.repWait = async (p) => { await p.waitForTimeout(3000); for (let i = 0; i < 20 && !(await p.evaluate(() => document.body.classList.contains('rep'))); i++) { await p.evaluate(() => repAuto(true)).catch(() => {}); await p.waitForTimeout(2000); } };
exports.reps = (p) => p.evaluate(() => { const st = frames.report.contentWindow.__inboxState(); return Object.values(st.reports); });
exports.tree = (p) => p.evaluate(async () => { const out = []; const walk = async (d, path) => { for await (const [n, h] of d.entries()) { if (h.kind === 'directory') await walk(h, [...path, n]); else out.push([...path, n].join('/')); } }; await walk(await navigator.storage.getDirectory(), []); return out.sort(); });
exports.readJ = (p, path) => p.evaluate(async path => { let d = await navigator.storage.getDirectory(); const a = path.split('/'); for (const x of a.slice(0, -1)) d = await d.getDirectoryHandle(x); return JSON.parse(await (await (await d.getFileHandle(a[a.length - 1])).getFile()).text()); }, path);
exports.writeJ = (p, path, j) => p.evaluate(async ([path, j]) => { let d = await navigator.storage.getDirectory(); const a = path.split('/'); for (const x of a.slice(0, -1)) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle(a[a.length - 1], { create: true })).createWritable(); await w.write(JSON.stringify(j)); await w.close(); }, [path, j]);
exports.check = () => { const t = { pass: 0, fail: 0 }; t.ok = (c, m, d) => { if (c) t.pass++; else { t.fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 600) : ''); } }; return t; };
exports.until = async (p, fn, ms) => { const end = Date.now() + (ms || 20000); for (;;) { let v = null; try { v = await fn(); } catch (e) {} if (v) return v; if (Date.now() > end) return null; await p.waitForTimeout(500); } };
exports.today = () => { const d = new Date(), z = n => String(n).padStart(2, '0'); return `${d.getFullYear()}-${z(d.getMonth() + 1)}-${z(d.getDate())}`; };
exports.P = { site: '견본산업(주)', permitNo: '제2026-1호', fileName: '허가증(견본).pdf', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }] }] };
// 측정 하나를 만들고 먼지 결과까지 넣어 성적서가 공유 폴더에 올라갈 때까지 기다림 → 성적서 파일 경로
exports.first = async (p, sample) => { const A = await exports.lab(p); const d = sample || exports.today();
  await exports.setup(p, A, exports.P, '#1', { sample: d, receipt: d, analysis: d }); await exports.fillDust(A); await exports.repWait(p);
  await exports.until(p, async () => { const rs = await exports.reps(p); return rs.length === 1 && rs[0].items.some(i => i.result); }, 30000);
  const path = await exports.until(p, async () => (await exports.tree(p)).find(x => /성적서_#1\.json$/.test(x)), 30000); return { A, path }; };
exports.repFrame = async p => (await p.$('iframe[title="성적서"]')).contentFrame();
