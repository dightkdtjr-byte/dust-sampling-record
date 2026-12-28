// 번호: 성적서 번호 끝 숫자 = 폴더 번호 / 만든 뒤 번호·채취일을 고치면?
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_no'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { repno: { '#1': 'MAMO-2026-37' } });
  let d = await T.dirs(p); console.log('A 만든 뒤', d, await f.evaluate(() => ({ sample: info.sample, round: rdRoundDate(), cur: RD.cur, repno: RD.stacks.map(c => RD.jobs[c].info.repno) })));
  R.chk(d.some(x => /^37\. .*#1$/.test(x)), 'A. 번호 37 → 「37. … #1」 폴더', d);
  R.chk(d.length === 2, 'A. 폴더 2개', d);
  // B: 채취일을 고침 (#1 지금 배출구)
  await f.click('[data-rd-step="info"]'); await p.waitForTimeout(500);
  const cur = await f.evaluate(() => RD.cur); console.log('cur', cur, await f.evaluate(() => info.sample));
  if (cur !== '#1') { await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(800); }
  await T.setInfo(f, 'ip-sample', '2026-12-20'); await p.waitForTimeout(6000); await T.idle(f); await p.waitForTimeout(3000); await T.idle(f);
  d = await T.dirs(p); console.log('B 채취일 고친 뒤(자동 저장)', d, await f.evaluate(() => ({ round: rdRoundDate(), samples: RD.stacks.map(c => c === RD.cur ? info.sample : RD.jobs[c].info.sample), path: SHV.path, err: SHV.err, msg: SHV.msg })));
  R.chk(d.some(x => /^37\. .*#1$/.test(x)) && d.length === 2, 'B. 채취일을 고친 뒤에도 #1 폴더는 37번 하나', d);
  // 다른 배출구로 가서 저장되게
  await f.click('.ri-st [data-rd-use="#2"]'); await p.waitForTimeout(1500); await f.evaluate(() => shAuto(100)); await p.waitForTimeout(1500); await T.idle(f);
  d = await T.dirs(p); console.log('B2 #2 저장 뒤', d, (await T.tree(p, 2)).filter(x => !/허가증/.test(x)));
  R.chk(d.length === 2 && d.some(x => /^37\. .*#1$/.test(x)), 'B2. 두 배출구 모두 저장한 뒤 폴더 2개 · 37 유지', d);
  // C: 다시 「만들기」
  await f.click('#rdInfoSave'); for (let i = 0; i < 60; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f);
  d = await T.dirs(p); console.log('C 다시 만들기 뒤', d);
  R.chk(d.length === 2 && d.some(x => /^37\. .*#1$/.test(x)), 'C. 다시 「만들기」 뒤 폴더 2개 · 37', d);
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e).slice(0, 600)); } R.done(); await T.close(); })();
