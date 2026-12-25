// 성적서가 시험기록부 묶음을 받을 때: 제외 항목 되돌리기 · 날짜별 실측산소·유량 · 결과 전 초안
//   node verify_js/rep_days.cjs <성적서발급시스템.html>
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#reports'); await p.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent) && window.SGS && window.ExcelJS; }, null, { timeout: 60000 });
  const out = await p.evaluate(async () => {
    const permit = { site: '견본산업(주)', permitNo: 'T-1', fileName: 'x.pdf', periods: [], stacks: [{ code: '#A-1', items: [{ name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: ['30(12)'] }, { name: '암모니아', unit: 'ppm', masterId: 'nh3', limits: ['30'] }, { name: '황화수소', unit: 'ppm', masterId: 'h2s', limits: ['6'] }] }] };
    const mk = (id, extra) => JSON.stringify({ v: 2, from: 'labform', batches: [Object.assign({ id, round: 'rd1', client: '견본기관', site: '견본산업(주)', stack: '#A-1', sampleDate: '2026-11-20', permit, items: [], flows: [], skips: [], o2days: [] }, extra)] });
    const run = async raw => { const ps = window.__sgsTest.inboxParse2(raw); const o = await window.__sgsTest.inboxAutoOne(ps[0]); return o; };
    const rep = () => Object.values(window.__sgsTest.reports()).find(x => x.labRound === 'rd1');
    const R = {};
    await run(mk('b0', { items: [{ masterId: 'dust', item: '먼지', unit: 'mg/Sm³', value: '5.1', text: '5.1' }] })); R.first = rep().items.map(i => i.name + ':' + (i.result || ''));
    await run(mk('b1', { skips: [{ masterId: 'h2s', name: '황화수소' }] })); R.skip = rep().items.map(i => i.name);
    await run(mk('b2', { skips: [] })); R.back = rep().items.map(i => i.name);
    await run(mk('b3', { o2days: [{ date: '2026-11-20', o2s: [9.8, 9.9, 10] }, { date: '2026-11-21', o2s: [11, 11.1, 11.2] }], flows: [{ kind: '먼지', hr: 24000, day: '2026-11-20' }, { kind: '금속', hr: 25000, day: '2026-11-20' }, { kind: '먼지', hr: 30000, day: '2026-11-21' }] }));
    const d = () => rep().pages[0].flow.days.map(x => ({ date: x.date, o2s: x.o2s, runs: x.runs.filter(r => r.hr).map(r => r.kind + r.hr) })); R.days = d();
    await run(mk('b4', { o2days: [{ date: '2026-11-20', o2s: [9.8, 9.9, 10] }, { date: '2026-11-21', o2s: [12, 12.1, 12.2] }], flows: [{ kind: '먼지', hr: 24000, day: '2026-11-20' }, { kind: '금속', hr: 25000, day: '2026-11-20' }, { kind: '먼지', hr: 31000, day: '2026-11-21' }] })); R.days2 = d();
    await run(mk('b5', { o2days: [{ date: '2026-11-21', o2s: [12, 12.1, 12.2] }], flows: [{ kind: '먼지', hr: 24000, day: '2026-11-20' }, { kind: '먼지', hr: 31000, day: '2026-11-21' }] })); R.days3 = d();
    await run(mk('b6', { o2days: [{ date: '2026-11-20', o2s: [9, 9.1, 9.2] }], flows: [{ kind: '먼지', hr: 24000, day: '2026-11-20' }] })); R.days4 = d();
    permit.stacks.push({ code: '#B-2', items: [{ name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: ['30(12)'] }] }); R.ens = await window.__lvEnsure({ reqNo: '의뢰-7', o2days: [{ date: '2026-11-22', o2s: [8, 8.1, 8.2] }], round: 'rd2', stack: '#B-2', site: '견본산업(주)', client: '견본기관', sampleDate: '2026-11-22', permit, skips: [] });
    R.n2 = Object.values(window.__sgsTest.reports()).filter(x => x.labRound === 'rd2').map(x => [x.requestNo, x.pages[0].flow && x.pages[0].flow.days[0].o2s]);
    return R;
  });
  const ok = [], bad = []; const t = (c, l) => (c ? ok : bad).push(l); const J = JSON.stringify;
  t(J(out.skip) === J(['먼지', '암모니아']), '제외한 물질은 성적서에서 빠짐'); t(J(out.back) === J(['먼지', '암모니아', '황화수소']), '제외를 풀면 되돌아옴');
  t(out.days.length === 2 && J(out.days[0].o2s) === J(['9.8', '9.9', '10']) && J(out.days[1].o2s) === J(['11', '11.1', '11.2']), '이틀 측정: 날짜마다 실측산소 3회 한 묶음');
  t(out.days[0].date === '' && out.days[1].date === '2026-11-21', '첫날은 시료채취일, 둘째 날은 그 날짜');
  t(J(out.days[0].runs) === J(['먼지24000', '금속25000']) && J(out.days[1].runs) === J(['먼지30000']), '유량도 날짜별로 나뉨');
  t(J(out.days2[1].o2s) === J(['12', '12.1', '12.2']) && J(out.days2[1].runs) === J(['먼지31000']), '기록지를 다시 넣으면 새 값으로 바뀜');
  t(out.days3.length === 2 && out.days3[0].o2s.every(v => v === '') && J(out.days3[0].runs) === J(['먼지24000']) && J(out.days3[1].o2s) === J(['12', '12.1', '12.2']) && J(out.days3[1].runs) === J(['먼지31000']), '둘째 날만 실측산소가 있어도 유량과 같은 날 자리에 들어감');
  t(out.days4.length === 1 && J(out.days4[0].o2s) === J(['9', '9.1', '9.2']) && J(out.days4[0].runs) === J(['먼지24000']), '하루로 줄면 둘째 날 묶음이 사라짐');
  t(out.ens === true && out.n2.length === 1 && out.n2[0][0] === '의뢰-7' && J(out.n2[0][1]) === J(['8', '8.1', '8.2']), '결과 전에도 성적서 초안: 의뢰문서·실측산소가 들어감');
  t(!errs.length, '화면 오류 없음');
  for (const l of ok) console.log('  ✓ ' + l); for (const l of bad) console.log('  ✕ ' + l); console.log('rep_days: 시험 통과 ' + ok.length + '/' + (ok.length + bad.length)); await b.close(); process.exit(bad.length ? 1 : 0);
})();
