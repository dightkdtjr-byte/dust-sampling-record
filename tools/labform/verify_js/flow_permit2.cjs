// 같은 사업장을 다시 측정: 허가증이 바뀌었을 때(기준 변경·물질 추가) 새 성적서가 새 허가증을 따르는가
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_permit2'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const P1 = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  const P2 = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['3'], masterId: 'h2s' }, { name: '암모니아', unit: 'ppm', limits: ['20'], masterId: 'nh3' }] }] };
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ st: x.stackCode, no: x.issueNo, round: x.labRound, items: (x.items || []).map(i => [i.name, String(i.result ?? ''), String(i.limit ?? '')]) })));
  const toRep = async (f) => { await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(8000); };
  // 측정 1 (12월 1일)
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P1); await p.waitForTimeout(800);
  console.log('측정1 시작', JSON.stringify(await f.evaluate(() => ({ stacks: RD.stacks, cur: RD.cur, step: (document.querySelector('.rv-stp.on') || {}).innerText }))));
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await T.setInfo(f, 'ip-sample', '2026-12-01'); await T.setInfo(f, 'ip-repno', 'MAMO-2026-01'); await f.click('#rdInfoSave');
  for (let i = 0; i < 60; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f);
  await T.quick(f, '#2', '황화수소', '2.5'); await toRep(f); const r1 = await reps(); console.log('측정1 성적서', JSON.stringify(r1), await T.dirs(p));
  // 측정 2: 같은 사업장, 바뀐 허가증 (12월 20일). 홈의 「이 허가증으로 새 측정」과 같은 길: 지금 측정을 닫고 새로
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
  await f.evaluate(() => { document.querySelector('#rdNewRound').click(); }); await p.waitForTimeout(1500); await T.go(p, '#work'); f = await T.lf(p);   // 「새 측정」을 누르면 첫 화면으로 가므로 작업 화면을 다시 엶
  await f.evaluate(P => { window.__labTest.setPermit(P); }, P2); await p.waitForTimeout(800);
  console.log('측정2 시작', JSON.stringify(await f.evaluate(() => ({ id: RD.id, stacks: RD.stacks, cur: RD.cur, step: (document.querySelector('.rv-stp.on') || {}).innerText }))));
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await T.setInfo(f, 'ip-sample', '2026-12-20'); await T.setInfo(f, 'ip-repno', 'MAMO-2026-02'); await f.click('#rdInfoSave');
  for (let i = 0; i < 60; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f);
  const d2 = await T.dirs(p); console.log('측정2 폴더', d2);
  R.chk(d2.length === 2 && d2.some(x => /^01\. /.test(x)) && d2.some(x => /^02\. /.test(x)), '0. 같은 사업장 두 번째 측정: 폴더 01 · 02 따로', d2);
  await T.quick(f, '#2', '황화수소', '4.1'); await T.quick(f, '#2', '암모니아', '3.1');
  const row = (await f.locator('[data-rd-o="#2"] .rv-r', { hasText: '황화수소' }).innerText()).replace(/\s+/g, ' '); R.chk(/초과/.test(row), '1. 시험기록부 쪽: 4.1 은 새 기준 3 초과', row);
  await toRep(f); const r2 = await reps(); console.log('측정2 뒤 성적서', JSON.stringify(r2));
  const id2 = await f.evaluate(() => RD.id), m = r2.find(x => x.round === id2);
  R.chk(!!m, '2. 두 번째 측정의 성적서가 따로 생김', r2.map(x => [x.no, x.round]));
  R.chk(m && (m.items.find(i => /황화수소/.test(i[0])) || [])[2] === '3', '3. 새 성적서 황화수소 허가배출기준 = 3 (바뀐 허가증)', m && m.items);
  R.chk(m && (m.items.find(i => /암모니아/.test(i[0])) || [])[1] === '3.1', '4. 새 성적서에 추가된 물질 암모니아 3.1 이 들어감', m && m.items);
  const o = r2.find(x => x.round !== id2); R.chk(o && (o.items.find(i => /황화수소/.test(i[0])) || [])[1] === '2.5', '5. 첫 측정 성적서 값(2.5)은 그대로', o && o.items);
  const note = await (await T.rep(p)).evaluate(() => (document.querySelector('.toast') || {}).innerText || ''); console.log('성적서 알림', note, JSON.stringify(await (await T.rep(p)).evaluate(() => (window.__inboxAuto || []).map(x => x.msg))));
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 80)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
