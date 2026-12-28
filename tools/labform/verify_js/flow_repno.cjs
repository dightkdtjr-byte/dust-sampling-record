// 배출구 둘 다 번호를 넣었을 때 성적서 번호·폴더 번호
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_repno'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { repno: { '#1': 'MAMO-2026-37', '#2': 'MAMO-2026-38' } });
  let d = await T.dirs(p); R.chk(d.some(x => /^37\. .*#1$/.test(x)) && d.some(x => /^38\. .*#2$/.test(x)) && d.length === 2, 'A. 37 → #1 폴더, 38 → #2 폴더', d);
  await T.quick(f, '#1', '황화수소', '1.2'); await T.quick(f, '#2', '황화수소', '2.5');
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ st: x.stackCode, no: x.issueNo, lv: x.lvIssue, fo: x.folderNo, round: x.labRound })));
  const toRep = async code => { await f.evaluate(() => rdSetStep('rep')); await p.waitForTimeout(1200); await f.click(`.rp-st [data-rd-use="${code}"]`).catch(() => {}); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } };
  await toRep('#2'); let r = null; for (let i = 0; i < 24; i++) { await p.waitForTimeout(1000); r = await reps(); if (r.length >= 1 && r.every(x => x.no)) break; }
  console.log('성적서 단계 #2 (최대 24초 기다림)', JSON.stringify(r), 'RD(ls) repno', await p.evaluate(() => { const o = JSON.parse(localStorage.getItem('labform-round-v1')); return o.stacks.map(c => [c, o.jobs[c] && o.jobs[c].info && o.jobs[c].info.repno, o.jobs[c] && o.jobs[c].sh && o.jobs[c].sh.path]); }));
  const dom = await (await T.rep(p)).evaluate(() => ({ no: (document.querySelector('#f-issueNo') || {}).value, ph: (document.querySelector('#f-issueNo') || {}).placeholder, st: (document.querySelector('#f-stack') || {}).value }));
  console.log('화면', JSON.stringify(dom));
  R.chk((r.find(x => /2/.test(x.st)) || {}).no === 'MAMO-2026-38' && dom.no === 'MAMO-2026-38', 'B. 성적서 #2 발급번호 = MAMO-2026-38 (화면 칸도)', { r, dom });
  await toRep('#1'); for (let i = 0; i < 20; i++) { await p.waitForTimeout(1000); r = await reps(); if (r.length === 2 && r.every(x => x.no)) break; }
  for (let i = 0; i < 30 && await (await T.rep(p)).evaluate(() => (document.querySelector('#f-stack') || {}).value) !== '#1'; i++) await p.waitForTimeout(500);
  const dom1 = await (await T.rep(p)).evaluate(() => ({ no: (document.querySelector('#f-issueNo') || {}).value, st: (document.querySelector('#f-stack') || {}).value }));
  console.log('성적서 단계 #1', JSON.stringify(r), JSON.stringify(dom1));
  R.chk((r.find(x => /1/.test(x.st)) || {}).no === 'MAMO-2026-37' && dom1.no === 'MAMO-2026-37', 'C. 성적서 #1 발급번호 = MAMO-2026-37', { r, dom1 });
  // D: 기본정보에서 #1 번호를 41 로 고치고 「만들기」를 다시 누름
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(900);
  await T.setInfo(f, 'ip-repno', 'MAMO-2026-41'); await f.click('#rdInfoSave'); for (let i = 0; i < 60; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f);
  d = await T.dirs(p); const tr = (await T.tree(p, 4)).filter(x => /#1\/시험기록부\/\d.*xlsx$/.test(x));
  R.chk(d.some(x => /^41\. .*#1$/.test(x)) && d.length === 2 && tr.length === 0 && (await T.tree(p, 3)).filter(x => /#1\/시험기록부\/\d\d\./.test(x)).length === 4, 'D. 번호를 41 로 고쳐 다시 만들기 → 폴더 41 · 항목 폴더 4개 그대로, 엑셀은 저절로 생기지 않음', { d, tr });
  const q1 = await f.evaluate(() => [...document.querySelectorAll('input[data-rd-q]')].map(e => e.dataset.rdQ.replace(/시험기록부_|\.xlsx/g, '') + '=' + e.value).filter(x => !/=$/.test(x)));
  R.chk(q1.includes('#1|황화수소|2=1.2') && q1.includes('#2|황화수소|2=2.5'), 'D. 넣은 값 그대로', q1);
  await toRep('#1'); for (let i = 0; i < 15; i++) { await p.waitForTimeout(1000); r = await reps(); if ((r.find(x => /1/.test(x.st)) || {}).no === 'MAMO-2026-41') break; }
  R.chk((r.find(x => /1/.test(x.st)) || {}).no === 'MAMO-2026-41' && r.length === 2, 'D. 성적서 #1 번호도 41 로 (성적서는 2개 그대로)', r);
  // E: 기본정보에서 번호만 고치고 「만들기」 대신 위 단계 단추로 넘어감
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await f.click('.ri-st [data-rd-use="#2"]'); const lock = await f.evaluate(() => RD.cur === '#2' || document.documentElement.inert); R.chk(lock, 'E. 배출구가 다 바뀔 때까지 입력을 막음', lock); await f.waitForFunction(() => RD.cur === '#2' && !document.documentElement.inert); await p.waitForTimeout(500);
  await T.setInfo(f, 'ip-repno', 'MAMO-2026-45'); await f.click('.rv-steps [data-rd-step="in"]'); await p.waitForTimeout(8000); await T.idle(f);
  d = await T.dirs(p); console.log('E', d);
  R.chk(d.some(x => /^45\. .*#2$/.test(x)), 'E. 번호를 45 로 고치고 단계 단추로 넘어가도 폴더 번호가 45', d);
  console.log('dialogs', T.dialogs, 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
