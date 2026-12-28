// 공정시험기준 원문에 방법검출한계가 없는 항목(황산화물·질소산화물·일산화탄소·총탄화수소): 낮은 값도 기록부와 성적서가 같은 숫자
//   · 예전 기본값(5·3 ppm)이 저장된 물질목록과 발급 전 성적서는 「-」로, 직접 고친 값과 발급완료 성적서는 그대로
//   node verify_js/no_dl.cjs <시험기록부.html> <성적서발급시스템.html>
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path');
const H = path.resolve(process.argv[2]), R = path.resolve(process.argv[3]);
let pass = 0, total = 0; const ck = (n, ok, d) => { total++; if (ok) pass++; console.log(`${ok ? '✓' : '✕'} ${n}${ok ? '' : ' → ' + JSON.stringify(d)}`); };
(async () => { const b = await chromium.launch(); try {
  const ctx = await b.newContext({ viewport: { width: 1600, height: 900 } }); const errs = [];
  const ready = async g => { await g.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 60000 }); await g.waitForTimeout(500); };
  const B = await ctx.newPage(); B.on('dialog', d => d.accept()); B.on('pageerror', e => errs.push(String(e))); await B.goto(pathToFileURL(R).href + '#reports'); await ready(B);
  const def = await B.evaluate(() => ['so2', 'co', 'nox', 'thc', 'h2s'].map(id => SGS.DEFAULT_MASTER.find(m => m.id === id).dl));
  ck('기본 물질목록: 네 항목은 「-」, 다른 항목(황화수소 0.5)은 그대로', def.join() === '-,-,-,-,0.5', def);
  // 예전 판이 저장해 둔 것
  await B.evaluate(async () => {
    const Store = window.__sgsTest.store, items = JSON.parse(JSON.stringify(SGS.DEFAULT_MASTER)); const at = id => items.find(m => m.id === id); at('so2').dl = '5'; at('nox').dl = '5'; at('co').dl = '5'; at('co').dlUser = true; at('thc').dl = '3';
    await Store.set('settings', 'master', { items, updatedAt: new Date().toISOString() });
    const rep = (id, issued) => ({ id, issueNo: 'MAMO-2026-90', stackName: '(주)가나다 #9', stackCode: '#9', issued, issuedAt: issued ? '2026-11-20' : '', updatedAt: new Date().toISOString(), pages: [{ id: 'p', sampleDate: '2026-11-10' }], items: [{ id: 'a', masterId: 'thc', name: '총탄화수소', unit: 'ppm', dl: '3', digits: 1, result: '2.1', limits: [], limit: '', pageId: 'p' }, { id: 'b', masterId: 'h2s', name: '황화수소', unit: 'ppm', dl: '0.5', digits: 1, result: '0.2', limits: [], limit: '', pageId: 'p' }] });
    await Store.set('reports', 'old1', rep('old1', false)); await Store.set('reports', 'old2', rep('old2', true));
  });
  await B.waitForTimeout(500); await B.reload(); await ready(B);
  const o = await B.evaluate(() => { const T = window.__sgsTest, m = id => T.master().find(x => x.id === id).dl, s = id => T.reports()[id].items.map(i => SGS.resultWithO2(i, '')); return { m: ['so2', 'nox', 'co', 'thc'].map(m).join(), a: s('old1').join(), b: s('old2').join() }; });
  ck('저장된 물질목록: 예전 5·3 은 「-」로, 직접 고친 일산화탄소 5 는 그대로', o.m === '-,-,5,-', o);
  ck('발급 전 성적서: 총탄화수소 2.1 은 숫자, 황화수소 0.2 는 불검출', o.a === '2.1,불검출', o); ck('발급완료 성적서는 그대로', o.b === '불검출,불검출', o);
  await B.evaluate(async () => { const Store = window.__sgsTest.store; await Store.del('settings', 'master'); await Store.del('reports', 'old1'); await Store.del('reports', 'old2'); }); await B.reload(); await ready(B);
  const bz = await B.evaluate(() => { const T = window.__sgsTest, g = (l, id) => { const x = l.find(m => m.id === id); return [x.method.replace('대기오염공정시험기준 ', ''), x.instrument, String(x.dl), x.digits, x.testDays].join('|'); }, hz = SGS.applyFieldMeasure([{ id: 'hydrazine', name: '하이드라진', dl: '', method: '대기오염공정시험기준 ES (확인 필요)', instrument: 'LC', digits: 3, testDays: 7 }]), old = [{ id: 'benzidine', name: '벤지딘', dl: '', method: '대기오염공정시험기준 ES (확인 필요)', instrument: 'LC', digits: 3, testDays: 7 }, { id: 'aniline', name: '아닐린', dl: '0.05', method: '대기오염공정시험기준 ES (확인 필요)', instrument: 'GC/MSD', digits: 2, testDays: 9 }], n = SGS.applyFieldMeasure(old), own = SGS.applyFieldMeasure([Object.assign({}, old[0], { method: 'ES 01518.2b', instrument: 'LC' })]); return [g(T.master(), 'benzidine'), g(T.master(), 'aniline'), g(n, 'benzidine'), g(n, 'aniline'), own[0].instrument, g(T.master(), 'hydrazine'), g(hz, 'hydrazine'), SGS.fillMethod({ masterId: 'hydrazine', method: 'ES (확인 필요)' }, 'hydrazine').dl, T.master().filter(m => /확인 필요/.test(m.method)).length]; });
  ck('하이드라진 HPLC 0.01 · 벤지딘 GC/ECD 0.01 · 아닐린 흡착관 GC/MS 0.03, 전에 저장한 「확인 필요」도 바뀌고 직접 고친 것은 그대로', bz.join() === 'ES 01518.1b|GC/ECD|0.01|2|7,ES 01520.b|ATD-GC/MSD|0.03|2|9,ES 01518.1b|GC/ECD|0.01|2|7,ES 01520.b|ATD-GC/MSD|0.05|2|9,LC,ES 01319.1e|HPLC|0.01|2|7,ES 01319.1e|HPLC|0.01|2|7,0.01,0', bz);
  // 기록부에서 낮은 값 → 성적서
  const p = await ctx.newPage(); p.on('dialog', d => d.accept()); p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(H).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const L = [['황산화물', 'so2', '0.8'], ['질소산화물', 'nox', '2.4'], ['일산화탄소', 'co', '4.9'], ['총탄화수소', 'thc', '2.1']];
  await p.evaluate(P => { window.__labTest.setPermit(P); }, { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: L.map(([name, masterId]) => ({ name, unit: 'ppm', masterId, limits: ['100'] })) }] }); await p.waitForTimeout(500);
  await p.bringToFront(); if (await p.locator('[data-rd-stack="#1"]').count()) await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(400); await p.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '가람산업(주)', sample: '2026-11-20' })));
  if (await p.locator('#rdStepNext').count()) { await p.click('#rdStepNext'); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(300); } await p.evaluate(() => window.__labTest.rdUse('#1')); await p.waitForTimeout(800);
  const keys = await p.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-r input[data-rd-q]')].filter(e => e.placeholder !== '%').map(e => [e.dataset.rdQ, e.closest('.rv-r').innerText.replace(/\s+/g, ' ')]));
  const lab = [], gas = keys.filter(k => !/총탄화수소/.test(k[1])).map(k => k[0]), thc = keys.filter(k => /총탄화수소/.test(k[1])).map(k => k[0]), order = [...gas, ...thc], vals = {};
  for (const k of order) { const lb = await p.evaluate(k => { const e = [...document.querySelectorAll('[data-rd-o="#1"] input[data-rd-q]')].find(x => x.dataset.rdQ === k); return (e.getAttribute('aria-label') || '') + ' ' + (e.parentElement.innerText || ''); }, k); const hit = L.find(x => lb.includes(x[0])) || L[order.indexOf(k)]; vals[hit[1]] = hit[2]; const q = p.locator(`[data-rd-o="#1"] input[data-rd-q=${JSON.stringify(k)}]`).first(); await q.fill(hit[2]); await q.press('Tab'); await p.waitForTimeout(400); }
  lab.push((await p.locator('[data-rd-o="#1"]').first().innerText()).replace(/\s+/g, ' ')); ck('네 항목 모두 칸이 따로 있음', Object.keys(vals).length === 4, [keys, vals]);
  await p.waitForTimeout(2600); await B.bringToFront(); await B.evaluate(() => window.dispatchEvent(new Event('focus'))); await B.waitForTimeout(3500);
  const r = await B.evaluate(() => { const r = Object.values(window.__sgsTest.reports()).find(r => r.stackCode === '#1'); return r ? { v: r.items.map(i => [i.masterId, SGS.resultWithO2(i, ''), i.dl]), msg: (window.__inboxAuto || []).map(x => x && x.msg) } : null; });
  ck('기록부: 불검출 표시 없음', lab.every(t => !/불검출/.test(t)), lab);
  ck('성적서: 0.8 · 2.4 · 4.9 · 2.1 이 멈추지 않고 그대로 들어감', r && L.every(([, id, v]) => r.v.some(x => x[0] === id && x[1] === v && x[2] === '-')) && !r.msg.some(m => /확인 필요/.test(m || '')), r);
  ck('화면 오류 없음', errs.length === 0, errs.slice(0, 3));
} catch (e) { total++; console.log('✖ ' + String(e && e.stack || e).slice(0, 1200)); } finally { await b.close(); }
  console.log(`no_dl: ${pass}/${total} 통과`); process.exit(pass === total ? 0 : 1); })();
