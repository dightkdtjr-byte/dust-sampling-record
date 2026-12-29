// 삭제 뒤 번호 당겨지기 (채취일은 건드리지 않음): 측정 A(1번·2번) 삭제 → 새 측정은 다시 1번?
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_del_report'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ id: x.id, st: x.stackCode, site: x.stackName || x.site || '', no: x.issueNo, fo: x.folderNo, round: x.labRound, sug: window.__sgsTest.suggestIssueNo(x.id) })));
  const toRep = async (f) => { await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(7000); };
  // 측정 1: 가람산업(주) #1 (번호 MAMO-2026-01), 측정 2: (주)가나다 #1 (번호 MAMO-2026-02)
  await T.make(p, f, { stacks: ['#1'], repno: { '#1': 'MAMO-2026-01' } }); await T.quick(f, '#1', '황화수소', '1.2'); await toRep(f);
  console.log('측정1', await T.dirs(p), JSON.stringify(await reps()));
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800); 
  await T.make(p, f, { P: H.PERMIT('(주)가나다'), stacks: ['#1'], repno: { '#1': 'MAMO-2026-02' } }); await T.quick(f, '#1', '황화수소', '2.2'); await toRep(f);
  const dA = await T.dirs(p), rA = await reps(); console.log('측정2', dA, JSON.stringify(rA));
  R.chk(dA.length === 2 && dA.some(x => /^01\. 가람/.test(x)) && dA.some(x => /^02\. \(주\)가나다/.test(x)), '0. 측정 둘: 01 가람 · 02 가나다', dA);
  // 측정 2(진행 중) 삭제
  await T.go(p, '#'); await p.waitForSelector('[data-cur-del]', { timeout: 20000 }); await p.click('[data-cur-del]');
  let d = null; for (let i = 0; i < 20; i++) { await p.waitForTimeout(500); d = await T.dirs(p); if (d.length === 1) break; }
  R.chk(d.length === 1 && /^01\. 가람/.test(d[0]), '1. 진행 중(가나다) 삭제 → 그 폴더만 지워지고 가람 폴더는 남음', d);
  const rB = await reps(); console.log('삭제 뒤 성적서', JSON.stringify(rB));
  R.chk(rB.length === 1 && !rB.some(x => x.no === 'MAMO-2026-02'), '2. 삭제한 측정의 성적서 초안(MAMO-2026-02)이 성적서 목록에 남지 않음', rB.map(x => [x.no, x.round]));
  const home = await p.evaluate(() => document.body.innerText.replace(/\s+/g, ' ')); const m = home.match(/발급 전 성적서 \d+건[^]*?사업장/); console.log('홈 일정:', m ? m[0].slice(0, 300) : home.slice(0, 300));
  // 새 측정 3: 견본산업(주) #1, 번호 안 넣음 → 폴더 「분석 전 …」, 성적서 번호 제안 MAMO-2026-02 ?
  await T.go(p, '#work'); f = await T.lf(p); await p.waitForTimeout(800);
  await T.make(p, f, { P: H.PERMIT('견본산업(주)'), stacks: ['#1'], repno: {} }); const d3 = await T.dirs(p); console.log('측정3 폴더', d3);
  R.chk(d3.some(x => /^분석 전 견본/.test(x)), '3. 번호를 안 넣은 새 측정 폴더는 「분석 전 …」', d3);
  const ex = await f.evaluate(() => { rdSetStep('info'); return new Promise(r => setTimeout(() => r({ ph: (document.querySelector('#ip-repno') || {}).placeholder, ex: [...document.querySelectorAll('[data-repno-ex]')].map(x => x.dataset.repnoEx) }), 1200)); }); console.log('기본정보 번호 예시', JSON.stringify(ex));
  { const want = `MAMO-${new Date().getFullYear()}-02`; R.chk(ex.ph === want && ex.ex[0] === want, `3b. 기본정보 번호 예시가 올해 연도 + 다음 번호 (${want})`, ex); }
  await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(600);
  await T.quick(f, '#1', '황화수소', '3.2'); await toRep(f); const rC = await reps(); const dom = await (await T.rep(p)).evaluate(() => ({ no: (document.querySelector('#f-issueNo') || {}).value, ph: (document.querySelector('#f-issueNo') || {}).placeholder }));
  console.log('측정3 성적서', JSON.stringify(rC), JSON.stringify(dom));
  const mine = rC.find(x => /견본/.test(x.site) || (x.round !== rA[0].round && x.round !== (rA[1] || {}).round));
  R.chk(mine && (mine.no === 'MAMO-2026-02' || (!mine.no && (dom.ph === 'MAMO-2026-02' || mine.sug === 'MAMO-2026-02'))), '4. 새 측정 성적서 번호(제안)가 폴더 번호 02 와 같음', { mine, dom });
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 60)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
