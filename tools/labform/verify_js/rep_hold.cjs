// 성적서(단독): 일부 먼저 발급한 뒤 발급완료된 쪽 값이 기록부와 달라지면 알림(값은 그대로) · 성적서에 없는 물질의 결과는 버리지 않고 알림 · 첫 발급번호 두 자리
//   node verify_js/rep_hold.cjs <성적서발급시스템.html>      값은 모두 합성 (가람산업(주) · (주)가나다)
const { chromium } = require('playwright'); const path = require('path'); const { pathToFileURL } = require('url');
const [html] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_hold.cjs <성적서발급시스템.html>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 600) : ''); } };
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1440, height: 900 } }); const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept());
  await p.goto(pathToFileURL(path.resolve(html)).href + '#reports');
  await p.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent) && window.SGS && window.__inboxState && window.__inboxState().ready; }, null, { timeout: 60000 });
  const R = await p.evaluate(async () => {
    const T = window.__sgsTest; const R = {}; const pre = T.settings().issuePrefix || '';
    R.no0 = [pre, T.suggestIssueNo()];
    const D = { name: '먼지', unit: 'mg/Sm³', masterId: 'dust', limits: ['30(12)'] }, N = { name: '암모니아', unit: 'ppm', masterId: 'nh3', limits: ['30'] };
    const mk = (id, round, site, stack, pitems, items, skips) => JSON.stringify({ v: 2, from: 'labform', batches: [{ id, round, client: '견본기관', site, stack, sampleDate: '2026-11-20', permit: { site, permitNo: 'T-7', fileName: 'x.pdf', periods: [], stacks: [{ code: stack, items: pitems }] }, items, flows: [], skips: skips || [], o2days: [] }] });
    const run = async raw => { const o = await T.inboxAutoOne(T.inboxParse2(raw)[0]); return o ? o.msg + (o.held ? ' [보류]' : '') : ''; };
    const st = id => { const s = window.__inboxState(); return { held: s.held.includes(id), done: s.done.includes(id) }; };
    const reps = rd => Object.values(T.reports()).filter(r => r.labRound === rd).map(r => [r.splitPart || 0, !!r.issued, r.items.map(i => i.name + '=' + i.result).join(',')]).sort();
    const dust = v => ({ masterId: 'dust', item: '먼지', unit: 'mg/Sm³', value: v, text: v, o2: { std: '12', meas: '9.9' } }), nh3 = v => ({ masterId: 'nh3', item: '암모니아', unit: 'ppm', value: v, text: v });
    // A. 일부 먼저 발급: -1(먼지) 발급완료, -2(암모니아) 남음 → 기록부의 먼지 값이 바뀜
    await run(mk('a1', 'rdA', '가람산업(주)', '#A-1', [D, N], [dust('5.1')]));
    const id = Object.values(T.reports()).find(r => r.labRound === 'rdA').id; await window.__lvOpenReport(id); await new Promise(r => setTimeout(r, 400));
    document.querySelector('#f-issueNo').value = '견본-2026-0007'; document.querySelector('#f-issueNo').dispatchEvent(new Event('input', { bubbles: true }));
    const cur = Object.values(T.reports()).find(r => r.labRound === 'rdA'); await window.__splitReport([cur.items.find(i => i.name === '먼지').id]);
    await T.toggleIssued(Object.values(T.reports()).find(r => r.labRound === 'rdA' && r.splitPart === 1).id);
    location.hash = '#reports'; await new Promise(r => setTimeout(r, 300));
    R.a = [await run(mk('a2', 'rdA', '가람산업(주)', '#A-1', [D, N], [dust('7.7'), nh3('1.2')])), reps('rdA'), st('a2')];
    R.a3 = [await run(mk('a3', 'rdA', '가람산업(주)', '#A-1', [D, N], [dust('5.1'), nh3('1.2')])), st('a3')];   // 값이 발급된 것과 같으면 알림 없음
    // B. 성적서·허가증에 없는 물질의 결과
    await run(mk('b1', 'rdB', '(주)가나다', '#B-2', [D], [dust('5.1')]));
    R.b = [await run(mk('b2', 'rdB', '(주)가나다', '#B-2', [D], [dust('5.1'), nh3('1.2')])), reps('rdB'), st('b2')];
    R.b3 = [await run(mk('b3', 'rdB', '(주)가나다', '#B-2', [D], [dust('5.1'), nh3('1.2')], [{ masterId: 'nh3', name: '암모니아' }])), st('b3')];   // 기록부에서 제외한 물질은 알리지 않음
    R.b4 = [await run(mk('b4', 'rdB', '(주)가나다', '#B-2', [D], [dust('5.1'), { masterId: 'nh3', item: '암모니아', unit: 'ppm', value: '', text: '' }])), st('b4')];   // 값이 없는 줄도 알리지 않음
    // C. 기록부에서 고친 허가배출기준 (묶음 항목의 limit)
    const lim = () => Object.values(T.reports()).filter(r => r.labRound === 'rdC').map(r => r.items.map(i => i.limit + (i.limitAuto === false ? ' 수동' : '')).join())[0];
    const dl = (v, l) => Object.assign(dust(v), { limit: l });
    await run(mk('c1', 'rdC', '견본산업(주)', '#C-3', [D], [dl('5.1', '30(12)')])); R.c1 = lim();
    await run(mk('c2', 'rdC', '견본산업(주)', '#C-3', [D], [dl('5.1', '20(12)')])); R.c2 = lim();
    await run(mk('c3', 'rdC', '견본산업(주)', '#C-3', [D], [dl('5.2', '25(12)')])); R.c3 = lim();
    { const r = Object.values(T.reports()).find(r => r.labRound === 'rdC'); await window.__lvOpenReport(r.id); await new Promise(x => setTimeout(x, 400)); const el = document.querySelector('#itemTable input.limit'); el.value = '15(12)'; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true })); document.querySelector('#btnSave').click(); await new Promise(x => setTimeout(x, 600)); location.hash = '#reports'; await new Promise(x => setTimeout(x, 300)); }
    R.c4 = lim(); await run(mk('c5', 'rdC', '견본산업(주)', '#C-3', [D], [dl('5.3', '25(12)')])); R.c5 = lim();
    return R;
  });
  ok(R.c1 === '30(12)', '기록부 기준이 허가증과 같으면 그대로 (수동 표시 없음)', R.c1);
  ok(R.c2 === '20(12) 수동' && R.c3 === '25(12) 수동', '기록부에서 고친 허가배출기준이 성적서에 들어감', [R.c2, R.c3]);
  ok(R.c4 === '15(12) 수동' && R.c5 === '15(12) 수동', '성적서에서 손으로 고친 기준은 기록부 값으로 덮지 않음', [R.c4, R.c5]);
  ok(!R.no0[0] || R.no0[1] === R.no0[0] + '01', '첫 발급번호는 두 자리 (…01)', R.no0);
  ok(/발급완료 성적서와 값이 다름 1건/.test(R.a[0]) && /보류/.test(R.a[0]), '발급완료된 쪽(-1) 값이 기록부와 다르면 알림', R.a[0]);
  ok(JSON.stringify(R.a[1]) === JSON.stringify([[1, true, '먼지=5.1'], [2, false, '암모니아=1.2']]), '발급완료 성적서 값은 그대로, 발급 전인 쪽만 넣음', R.a[1]);
  ok(R.a[2].held && !R.a[2].done, '묶음이 알림(보류)에 남음', R.a[2]);
  ok(!/값이 다름/.test(R.a3[0]) && !R.a3[1].held, '발급된 값과 같으면 알림 없음', R.a3);
  ok(/성적서에 없는 항목 1건/.test(R.b[0]) && R.b[2].held && !R.b[2].done, '성적서에 없는 물질의 결과: 알림(보류)', [R.b[0], R.b[2]]);
  ok(JSON.stringify(R.b[1]) === JSON.stringify([[0, false, '먼지=5.1']]), '성적서 값은 그대로', R.b[1]);
  ok(!R.b3[1].held && !/없는 항목/.test(R.b3[0]), '기록부에서 제외한 물질은 알리지 않음', R.b3);
  ok(!R.b4[1].held && !/없는 항목/.test(R.b4[0]), '값이 없는 줄은 알리지 않음', R.b4);
  ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_hold: ${pass}/${pass + fail} 통과`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
