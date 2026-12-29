// 진행 중 측정 삭제: 채취일 고친 뒤 / 삭제 뒤 성적서·보낸 묶음 / 삭제 뒤 번호
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_del_moved'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } });
  await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#2', '황화수소', '2.5'); await p.waitForTimeout(5000); await T.idle(f);
  // 성적서 단계에 한 번 들어가 성적서 초안이 생기게
  await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(4000);
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ st: x.stackCode, no: x.issueNo, round: x.labRound, n: (x.items || []).filter(i => String(i.result ?? '') !== '').length })));
  console.log('삭제 전 성적서', JSON.stringify(await reps()), await T.dirs(p));
  // #1 채취일을 고침 (지금 배출구는 #2 일 수 있음 → #1 로)
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(900);
  await T.setInfo(f, 'ip-sample', '2026-12-20'); await p.waitForTimeout(6500); await T.idle(f);
  const d1 = await T.dirs(p); console.log('채취일 고친 뒤 폴더', d1, JSON.stringify(await p.evaluate(() => { const o = JSON.parse(localStorage.getItem('labform-round-v1')); return { cur: o.cur, paths: o.stacks.map(c => (o.jobs[c].sh || {}).path) }; })));
  // 홈 → 삭제
  await T.go(p, '#'); await p.waitForSelector('[data-cur-del]', { timeout: 20000 }); await p.click('[data-cur-del]');
  let d2 = null; for (let i = 0; i < 20; i++) { await p.waitForTimeout(500); d2 = await T.dirs(p); if (!d2.length) break; }
  console.log('삭제 뒤 폴더', d2, (await T.tree(p, 3)).filter(x => /_프로그램용|회차/.test(x) === false).slice(0, 30));
  R.chk(d2.length === 0, 'A. (채취일을 고친 뒤) 홈 「삭제」 → 그 측정의 서버 폴더가 모두 지워짐', d2);
  const left = await p.evaluate(() => ({ rd: localStorage.getItem('labform-round-v1'), ob: (JSON.parse(localStorage.getItem('suite-results-v2') || '{}').batches || []).map(b => [b.stack, b.round, b.items.length]), done: JSON.parse(localStorage.getItem('suite-results-done') || '[]').length, keys: Object.keys(localStorage).filter(k => /suite|labform-(round|share|entry|info)/.test(k)) }));
  console.log('삭제 뒤 브라우저 값', JSON.stringify(left));
  const r2 = await reps(); console.log('삭제 뒤 성적서 목록', JSON.stringify(r2));
  R.chk(r2.length === 0, 'B. 측정을 삭제하면 그 측정의 (발급 전) 성적서 초안도 성적서 목록에서 사라짐', r2);
  const home = await p.evaluate(() => document.body.innerText.replace(/\s+/g, ' ').slice(0, 900)); console.log('홈', home.slice(0, 500));
  // C. 같은 허가증으로 다시 측정 (번호 없이) → 폴더 번호
  await T.go(p, '#work'); const f2 = await T.lf(p); await p.waitForTimeout(800);
  await T.make(p, f2, { stacks: ['#1'], repno: {} }); const d3 = await T.dirs(p); console.log('다시 만든 폴더', d3);
  R.chk(d3.length === 1 && /^분석 전 /.test(d3[0]), 'C. 모두 삭제한 뒤 번호 없이 다시 만들면 「분석 전 …」 하나', d3);
  await T.quick(f2, '#1', '황화수소', '1.2'); await f2.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(8000);
  const r3 = await reps(); const dom = await (await T.rep(p)).evaluate(() => ({ no: (document.querySelector('#f-issueNo') || {}).value, ph: (document.querySelector('#f-issueNo') || {}).placeholder }));
  console.log('새 측정 성적서', JSON.stringify(r3), JSON.stringify(dom));
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
