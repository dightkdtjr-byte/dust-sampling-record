// 성적서가 생긴 뒤 채취일을 고치면 성적서 채취일도 바뀌는가 (스택파일럿을 나중에 넣으면 채취일이 바뀜)
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_date'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], repno: { '#1': 'MAMO-2026-37' } });
  await T.quick(f, '#1', '황화수소', '1.2');
  const reps = async () => (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => ({ no: x.issueNo, round: x.labRound, pages: (x.pages || []).map(g => g.sampleDate), dl: x.deadline, items: (x.items || []).map(i => [i.name, String(i.result ?? '')]).filter(i => i[1]) })));
  const toRep = async () => { await f.evaluate(() => rdSetStep('rep')); for (let i = 0; i < 30; i++) { await p.waitForTimeout(500); if (await p.evaluate(() => document.body.classList.contains('rept'))) break; } await p.waitForTimeout(7000); };
  await toRep(); const r1 = await reps(); console.log('처음 성적서', JSON.stringify(r1), '시험기록부 채취일', await f.evaluate(() => info.sample));
  await f.evaluate(() => rdSetStep('info')); await p.waitForTimeout(700); await T.setInfo(f, 'ip-sample', '2026-12-10'); { const no = await f.evaluate(() => ['ip-analysis', 'ip-ana1', 'ip-ana2'].filter(i => document.getElementById(i))); R.chk(!no.length, '기본정보에 분석일자·분석기간 칸 없음', no); const has = await f.evaluate(() => ['ip-sample', 'ip-receipt', 'ip-hour'].filter(i => document.getElementById(i))); R.chk(has.join() === 'ip-hour', '기본정보에 방문일·시료인수일 칸 없음, 인수 시간은 있음', has); }
  await f.click('#rdInfoSave'); for (let i = 0; i < 80; i++) { const s = await f.evaluate(() => (document.querySelector('.rv-stp.on') || {}).innerText || ''); if (/시험기록부/.test(s)) break; await p.waitForTimeout(500); } await T.idle(f);
  await T.quick(f, '#1', '황화수소', '1.3');   // 값도 한 번 고침 (묶음이 새로 나가게)
  const ob = await f.evaluate(() => (JSON.parse(localStorage.getItem('suite-results-v2') || '{}').batches || []).map(b => [b.stack, b.sampleDate, b.items.map(i => i.text)])); console.log('묶음', JSON.stringify(ob));
  await toRep(); const r2 = await reps(); const dom = await (await T.rep(p)).evaluate(() => [...document.querySelectorAll('input')].filter(e => /sample/i.test(e.id + e.name + (e.dataset.k || '')) || e.type === 'date').map(e => [e.id || e.dataset.k || e.name, e.value]).slice(0, 6));
  console.log('채취일 고친 뒤 성적서', JSON.stringify(r2), JSON.stringify(dom), await T.dirs(p));
  R.chk(r2.length === 1, '성적서는 하나 그대로', r2.map(x => x.no));
  R.chk(r2[0] && r2[0].pages.join() === '2026-12-10', '성적서 시료채취일이 고친 채취일(2026-12-10)로 바뀜', r2[0] && r2[0].pages);
  { const rc = await (await T.rep(p)).evaluate(() => Object.values(window.__sgsTest.reports()).map(x => x.pages[0].receiptDate)); R.chk(rc.join() === '2026-12-10', '시료인수일도 채취일을 따라감', rc); }
  R.chk(r2[0] && r2[0].items[0] && r2[0].items[0][1] === '1.3', '값은 1.3 으로 반영', r2[0] && r2[0].items);
  console.log('dialogs', T.dialogs.map(x => x.slice(0, 80)), 'errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
