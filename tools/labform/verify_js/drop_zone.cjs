// 끌어 넣는 칸: 넣기 전 · 끌고 오는 중 · 넣은 뒤 세 상태, 첫 화면에 끌고 와도 목록이 움직이지 않음, 놓거나 나가면 표시가 꺼짐
// + 시험방법 번호: 총탄화수소 ES 01507.1e 는 2027-07-01 부터 (고시 제2026-48호 부칙 ①)
//   node verify_js/drop_zone.cjs <LABVAULT.html>
const { chromium } = require('playwright'); const fs = require('fs'), http = require('http');
let pass = 0, total = 0; const ck = (n, ok, d) => { total++; if (ok) pass++; else console.log(`✕ ${n} → ${JSON.stringify(d).slice(0, 500)}`); };
(async () => { const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(process.argv[2]).pipe(r); }).listen(0); const b = await chromium.launch(); try {
  const p = await (await b.newContext({ viewport: { width: 1440, height: 900 } })).newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await p.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1800);
  const over = (f, q) => f.evaluate(q => { const dt = new DataTransfer(); dt.items.add(new File(['x'], 'a.xlsx')); document.querySelector(q).dispatchEvent(new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt })); }, q);
  const box = () => p.evaluate(() => { const e = document.querySelector('#fwBody'), r = e.firstElementChild.getBoundingClientRect(); return { top: Math.round(r.top), left: Math.round(r.left), h: Math.round(r.height), say: getComputedStyle(e, '::after').content, on: e.classList.contains('fw-over') }; });
  const h0 = await box(); await over(p, '#fwBody'); const h1 = await box(); await p.waitForTimeout(900); const h2 = await box();
  ck('첫 화면: 끌고 와도 목록 자리가 그대로', h0.top === h1.top && h0.left === h1.left && h0.h === h1.h, { h0, h1 }); ck('첫 화면: 끌고 오면 바탕이 바뀌고 나가면 꺼짐', h1.on && !h2.on, { h1, h2 });
  await p.evaluate(() => { location.hash = '#work'; }); let f = null; for (let i = 0; i < 150 && !f; i++) { for (const x of p.frames()) if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; await p.waitForTimeout(200); }
  const see = q => f.evaluate(q => { const e = document.querySelector(q), s = getComputedStyle(e); return { t: e.innerText.replace(/\s+/g, ' ').trim(), bg: s.backgroundColor, bs: s.borderStyle, doc: !!e.querySelector('.dz-doc') }; }, q);
  await f.waitForSelector('#rdPermitDrop'); const p0 = await see('#rdPermitDrop'); await over(f, '#rdPermitDrop'); await p.waitForTimeout(250); const p1 = await see('#rdPermitDrop');
  ck('허가증 칸: 문서 그림·점선 없음', p0.doc && p0.bs !== 'dashed' && /허가증 넣기/.test(p0.t), p0); ck('허가증 칸: 끌고 오면 바탕이 바뀌고 글은 그대로', p1.t === p0.t && p1.bg !== p0.bg, { p0, p1 });
  const it = (n, u, l, m) => ({ name: n, unit: u, limits: [l], masterId: m }); await f.evaluate(P => window.__labTest.setPermit(P), { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('먼지', 'mg/Sm³', '10(12)', 'dust')] }, { code: '#2', items: [it('황화수소', 'ppm', '5', 'h2s')] }] });
  for (const s of ['#1', '#2']) { await f.click(`.pmc-pick[data-rd-stack="${s}"]`); await p.waitForTimeout(250); } await f.click('#rdStepNext'); await p.waitForTimeout(300); await f.click('#rdInfoSave'); await f.waitForSelector('.rv-spd', { timeout: 60000 }); await p.waitForTimeout(1500);
  const Q = c => `[data-rd-o="${c}"] .rv-spd`; const a0 = await see(Q('#1')); await over(f, Q('#2')); await p.waitForTimeout(200); const a1 = await see(Q('#1')), a2 = await see(Q('#2')); await p.waitForTimeout(800); const a3 = await f.evaluate(() => document.body.classList.contains('dz-on'));
  ck('배출구 칸: 넣기 전', a0.doc && a0.bs !== 'dashed' && /파일 고르기/.test(a0.t), a0); ck('끌고 오면 모든 칸이 밝아지고 올린 칸은 더 진함', a1.bg !== a0.bg && a2.bg !== a1.bg, { a0, a1, a2 }); ck('나가면 꺼짐', !a3, a3);
  await f.evaluate(() => { withJob('#1', () => { entry.job.files.push({ name: '통합시료채취기록부_261227.xlsx', hash: 'a' }); }); render(); }); await p.waitForTimeout(300); const c1 = await see(Q('#1'));
  ck('넣은 뒤: 파일 이름과 「더 넣기」', /시료채취기록부 1개/.test(c1.t) && /통합시료채취기록부_261227\.xlsx/.test(c1.t) && /더 넣기/.test(c1.t), c1);
  const lab = await f.evaluate(() => ['2026-12-07', '2027-06-30', '2027-07-01'].map(d => methodForEdition('ES 01507.1e, ES 01507.2e, ES 01301.1e', editionAt(d, ''))).concat(methodForEdition('ES 01507.1e', editionAt('', '')) === methodForEdition('ES 01507.1e', editionAt(new Date().toLocaleDateString('sv'), ''))));
  const w = ['ES 01507.1d, ES 01507.2e, ES 01301.1f', 'ES 01507.1d, ES 01507.2e, ES 01301.1f', 'ES 01507.1e, ES 01507.2f, ES 01301.1f']; ck('시험기록부: 총탄화수소 번호는 2027-07-01 채취분부터 바뀜', JSON.stringify(lab) === JSON.stringify([...w, true]), lab);
  await f.evaluate(() => rdSetStep('rep')); let rf = null; for (let i = 0; i < 100 && !rf; i++) { for (const x of p.frames()) if (await x.evaluate(() => !!(window.SGS && window.__sgsTest)).catch(() => false)) rf = x; await p.waitForTimeout(200); }
  const rp = rf && await rf.evaluate(() => ['2026-12-07', '2027-06-30', '2027-07-01'].map(d => SGS.methodForDate('ES 01507.1e, ES 01507.2e, ES 01301.1e', d, '')).concat(SGS.applyMethodRevisions(SGS.DEFAULT_MASTER).find(m => m.id === 'thc').method === SGS.methodForDate('대기오염공정시험기준 ES 01507.1e', '', '')));
  ck('성적서: 총탄화수소 번호도 같음', JSON.stringify(rp) === JSON.stringify([...w, true]), rp); ck('화면 오류 없음', !errs.length, errs);
  } catch (e) { ck('끝까지 돌지 못함', false, String(e)); } finally { await b.close(); srv.close(); } console.log(`drop_zone: ${pass}/${total} 통과`); process.exit(pass === total ? 0 : 1); })();
