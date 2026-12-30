// 계산·표기 규칙: 시험기록부와 성적서의 판정(검출/불검출, 초과)이 표기값 기준으로 같은가 · 음수 · 실측산소 고침 · 결과가 없어지면 성적서 값도 비움
//   node verify_js/calc_rule.cjs <시험기록부.html> <성적서발급시스템.html>
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path');
const H = path.resolve(process.argv[2]), R = path.resolve(process.argv[3]);
let pass = 0, total = 0; const ck = (n, ok, d) => { total++; if (ok) pass++; console.log(`${ok ? '✓' : '✕'} ${n}${ok ? '' : ' → ' + JSON.stringify(d)}`); };
(async () => { const b = await chromium.launch(); try {
  const ctx = await b.newContext({ viewport: { width: 1900, height: 900 } }); const p = await ctx.newPage(); p.on('dialog', d => d.accept()); const errs = []; p.on('pageerror', e => errs.push(String(e)));
  await p.goto(pathToFileURL(H).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const B = await ctx.newPage(); B.on('dialog', d => d.accept()); B.on('pageerror', e => errs.push(String(e))); await B.goto(pathToFileURL(R).href + '#reports'); await B.waitForFunction(() => { const c = document.querySelector('#storeChip'); return c && !/연결 중/.test(c.textContent); }, null, { timeout: 60000 });
  // ── 성적서 함수: 표기 자릿수로 맺은 값으로 판정
  const fn = await B.evaluate(() => ({
    nd: [SGS.formatResult('0.47', '0.5', 1), SGS.formatResult('0.44', '0.5', 1), SGS.formatResult('0.45', '0.5', 1), SGS.formatResult('0.025', '0.03', 2), SGS.formatResult('0.0249', '0.03', 2), SGS.formatResult('-0.04', '-', 1), SGS.formatResult('4.96', '5', 1), SGS.formatResult('4.94', '5', 1)],
    ex: [SGS.exceedFlag('10.04', '-', '10(12)', 'mg/Sm³', 1), SGS.exceedFlag('10.05', '-', '10(12)', 'mg/Sm³', 1), SGS.exceedFlag('30.04', '-', '30', 'ppm', 1), SGS.exceedFlag('0.0504', '-', '0.05', 'ppm', 2), SGS.exceedFlag('0.055', '-', '0.05', 'ppm', 2),
      SGS.exceedFlag('50.4', '3.2', '0.00005 mg/Sm³', 'ng/Sm³', 0), SGS.exceedFlag('50.6', '3.2', '0.00005 mg/Sm³', 'ng/Sm³', 0), SGS.exceedFlag('0.47', '0.5', '0.4', 'ppm', 1), SGS.exceedFlag('0.44', '0.5', '0.4', 'ppm', 1), SGS.exceedFlag('10.04', '-', '10', 'ppm')] }));
  ck('성적서 표기: 검출한계 바로 아래 값은 표기값으로 판정', JSON.stringify(fn.nd) === JSON.stringify(['0.5', '불검출', '0.5', '0.03', '불검출', '0.0', '5.0', '불검출']), fn.nd);
  ck('성적서 초과 판정: 표기값으로 (단위 환산 포함)', JSON.stringify(fn.ex) === JSON.stringify(['', '초과', '', '', '초과', '', '초과', '초과', '', '초과']), fn.ex);
  // ── 값 바로 넣기 → 성적서
  await p.bringToFront();
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [
    { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] },
    { code: '#2', items: [{ name: '황산화물', unit: 'ppm', masterId: 'so2', limits: ['100(4)'] }, { name: '질소산화물', unit: 'ppm', masterId: 'nox', limits: ['200(6)'] }, { name: '일산화탄소', unit: 'ppm', masterId: 'co', limits: ['300'] }] }] };
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
  await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(400); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(400);
  await p.evaluate(() => window.__labTest.setInfo(Object.assign(window.__labTest.info(), { client: '가람산업(주)', sample: '2026-11-20' })));
  if (await p.locator('#rdStepNext').count()) { await p.click('#rdStepNext'); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(300); }
  await p.evaluate(() => window.__labTest.rdUse('#1')); await p.waitForTimeout(800);
  const qi = name => p.locator('[data-rd-o="#1"] .rv-r', { hasText: name }).locator('input[data-rd-q]');
  const put = async (name, v, o) => { await p.bringToFront(); const q = qi(name); await q.first().fill(v); await q.first().press('Tab'); if (o !== undefined) { await q.nth(1).fill(o); await q.nth(1).press('Tab'); } };
  const rowTxt = name => p.locator('[data-rd-o="#1"] .rv-r', { hasText: name }).first().innerText().then(t => t.replace(/\s+/g, ' '));
  const sync = async () => { await p.waitForTimeout(2600); await B.bringToFront(); await B.evaluate(() => window.dispatchEvent(new Event('focus'))); await B.waitForTimeout(3000); };
  const rep = code => B.evaluate(code => { const r = Object.values(window.__inboxState().reports).find(r => r.stackCode === code); if (!r) return null; const o = { last: (window.__inboxAuto || []).slice(-1).map(x => x && x.msg)[0], o2s: JSON.stringify(((r.pages[0].flow || {}).days || []).map(d => (d.o2s || []).map(String))) };
    for (const i of r.items) o[i.name] = [String(i.result ?? ''), SGS.resultWithO2(i, ''), SGS.exceedFlag(i.result, i.dl, i.limit, i.unit, i.digits)]; return o; }, code);
  const ob = () => p.evaluate(() => { const x = window.__labTest.outbox2().batches.find(b => b.stack === '#1'); return x ? { items: x.items.map(i => [i.item, i.text, i.value, i.nd]), blank: (x.blank || []).map(k => k.item) } : null; });
  const of = (r, n) => (r && Object.keys(r).filter(k => k.replace(/\s/g, '').startsWith(n)).map(k => r[k])[0]) || [];

  await put('먼지', '4.2', '11.5'); await put('황화수소', '0.47'); await sync(); let r = await rep('#1');
  ck('검출한계 바로 아래 값(황화수소 0.47, 검출한계 0.5): 기록부 0.5 = 성적서 0.5', /0\.5/.test(await rowTxt('황화수소')) && of(r, '황화수소')[0] === '0.47' && of(r, '황화수소')[1] === '0.5', [await rowTxt('황화수소'), r]);
  ck('실측산소 11.5 가 성적서 실측산소 칸에', /^\[\["11\.5"/.test(r.o2s) && of(r, '먼지')[0] === '3.97', r);
  await put('먼지', '4.2', '9.8'); await sync(); r = await rep('#1');
  ck('실측산소를 9.8 로 고치면 성적서 실측산소도 9.8', /^\[\["9\.8"/.test(r.o2s) && of(r, '먼지')[0] === '3.37', r);
  await put('먼지', '4.2', '-3'); await sync(); const t3 = await rowTxt('먼지'); r = await rep('#1'); let o = await ob();
  ck('실측산소 -3: 보정하지 않고 「실측산소 (값 확인|입력)」', /실측산소 (값 확인|입력)/.test(t3) && !o.items.some(i => i[0] === '먼지'), [t3, o]);
  ck('결과가 없어지면 성적서의 옛 결과도 비움 (황화수소는 그대로)', o.blank.includes('먼지') && of(r, '먼지')[0] === '' && of(r, '황화수소')[0] === '0.47' && /비운 결과 1건/.test(r.last || ''), [o, r]);
  await put('먼지', '10.04', '12'); await put('황화수소', '5.04'); await sync(); r = await rep('#1'); o = await ob();
  ck('기준 바로 위 값(먼지 10.04 · 기준 10, 황화수소 5.04 · 기준 5): 두 쪽 모두 초과 아님', !/초과/.test(await rowTxt('먼지')) && of(r, '먼지')[1] === '10.0(12)' && of(r, '먼지')[2] === '' && of(r, '황화수소')[1] === '5.0' && of(r, '황화수소')[2] === '' && o.blank.length === 0, [await rowTxt('먼지'), r, o]);
  await put('먼지', '10.05', '12'); await sync(); r = await rep('#1');
  ck('먼지 10.05 는 두 쪽 모두 초과', /초과/.test(await rowTxt('먼지')) && of(r, '먼지')[1] === '10.1(12)' && of(r, '먼지')[2] === '초과', [await rowTxt('먼지'), r]);
  await put('황화수소', '-1'); await put('먼지', '-0.04', '12'); await sync(); const t5 = [await rowTxt('황화수소'), await rowTxt('먼지')]; r = await rep('#1'); o = await ob();
  ck('음수: 불검출은 값 없이 보내 성적서도 불검출, 0.0 은 0.00 (부호 뗀 양수로 가지 않음, 자릿수 그대로)', /불검출/.test(t5[0]) && of(r, '황화수소')[0] === '불검출' && of(r, '먼지')[0] === '0.00' && of(r, '먼지')[1] === '0.0(12)' && !o.items.some(i => /^(1|0\.04)$/.test(String(i[2]))), [t5, o, r]);
  // 성적서에서 손으로 고친 값은 기록부 결과가 없어져도 그대로
  await put('황화수소', '1.2'); await sync();
  await B.evaluate(() => { const r = Object.values(window.__sgsTest.reports()).find(r => r.stackCode === '#1'); r.items.find(i => /황화수소/.test(i.name)).result = '2.2'; });
  await put('황화수소', '-'); await sync(); const t6 = await rowTxt('황화수소'); r = await rep('#1'); o = await ob();
  ck('손으로 고친 성적서 값은 비우지 않음', /숫자만 입력/.test(t6) && o.blank.includes('황화수소') && of(r, '황화수소')[0] === '2.2', [t6, o, r]);
  // ── 기록부 화면: 회차별 실측산소 (황산화물·질소산화물·일산화탄소)
  await p.bringToFront(); await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(300); await p.evaluate(() => window.__labTest.rdUse('#2')); await p.waitForTimeout(800);
  const F = '시험기록부_SOx, CO, NOx.xlsx', vals = {}; [42.1, 43.0, 41.6, 61.2, 60.4, 62.0, 12.5, 13.1, 12.8].forEach((d, i) => { vals['계산과정!D' + (5 + i)] = String(d); }); [10.2, 11.0, 9.5].forEach((x, i) => { vals['계산과정!G' + (5 + i)] = String(x); });
  await p.evaluate(f => { location.hash = '#f=' + encodeURIComponent(f) + '&t=in'; }, F); await p.waitForSelector('.entry [data-ec]', { timeout: 60000 });
  const cells = Object.keys(vals); for (const k of cells) await p.fill(`[data-ec="${k}"]`, vals[k]); await p.press(`[data-ec="${cells[cells.length - 1]}"]`, 'Tab');
  await p.waitForTimeout(900); await p.waitForFunction(f => window.__labTest.calcOf(f) && !document.querySelector('#entRes .rcol-h .hint'), F, { timeout: 60000 });
  const card = await p.evaluate(() => document.querySelector('#entRes .rcard').innerText.replace(/\s+/g, ' ')); await sync(); r = await rep('#2');
  ck('회차별 실측산소: 카드에 「회차별 10.2 · 11 · 9.5」, 성적서 실측산소 세 칸', /실측 회차별 10\.2 · 11 · 9\.5 %/.test(card) && !/실측 없음/.test(card) && r && r.o2s === '[["10.2","11","9.5"]]' && of(r, '황산화물')[0] === '66.95', [card, r]);
  ck('화면 오류 없음', errs.length === 0, errs.slice(0, 3));
} catch (e) { total++; console.log('✖ ' + String(e && e.stack || e).slice(0, 1200)); } finally { await b.close(); }
  console.log(`calc_rule: ${pass}/${total} 통과`); process.exit(pass === total ? 0 : 1); })();
