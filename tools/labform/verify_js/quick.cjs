// 값 바로 넣기 (v3.0): 배출구 표에서 결과 값만 넣으면 자릿수·불검출·초과를 판독하고 성적서 자리로 보냄
//   node verify_js/quick.cjs <시험기록부.html> [스크린샷]
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1900, height: 900 } }); p.on('dialog', d => d.accept());
  const errs = []; p.on('pageerror', e => errs.push(String(e)));
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 600))); };
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(300); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(300);
  if (await p.locator('#rdStepNext').count()) { await p.click('#rdStepNext'); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(300); }
  const q = (code, frag) => p.locator(`[data-rd-o="${code}"] .rv-r`, { hasText: frag }).locator('input[data-rd-q]');
  const row = async (code, frag) => (await p.locator(`[data-rd-o="${code}"] .rv-r`, { hasText: frag }).innerText()).replace(/\s+/g, ' ');
  const put = async (loc, v) => { await loc.fill(v); await loc.press('Tab'); await p.waitForTimeout(700); };
  ok(await q('#1', '황화수소').count() === 1 && await q('#1', '먼지').count() === 2, '항목마다 값 칸 · 산소 보정 항목은 실측산소 칸도');
  await put(q('#1', '황화수소'), '1.23456789'); let t = await row('#1', '황화수소');
  ok(/1\.2/.test(t) && /자리/.test(t) && /직접 입력/.test(t), '자릿수가 많으면 알림 · 판독 값', t);
  await put(q('#1', '황화수소'), '7.1'); t = await row('#1', '황화수소'); ok(/초과/.test(t), '허가배출기준 초과', t);
  await put(q('#1', '황화수소'), 'abc'); t = await row('#1', '황화수소'); ok(/숫자만/.test(t), '숫자가 아니면 알림', t);
  await put(q('#1', '황화수소'), '0.0001'); t = await row('#1', '황화수소'); ok(/불검출/.test(t), '방법검출한계보다 작으면 불검출', t);
  await put(q('#1', '염화수소'), '0.512'); t = await row('#1', '염화수소'); ok(/ 0\.5 /.test(t), "염화수소 값", t);
  await put(q('#1', '먼지').first(), '4.2'); t = await row('#1', '먼지'); ok(/실측산소 입력/.test(t), '산소 보정 항목: 실측산소가 없으면 알림', t);
  await put(q('#1', '먼지').nth(1), '11.5'); t = await row('#1', '먼지'); ok(!/실측산소 입력/.test(t) && /\d\.\d/.test(t), '실측산소를 넣으면 보정한 값', t);
  await put(q('#2', '황화수소'), '2.5'); t = await row('#2', '황화수소'); const t1 = await row('#1', '염화수소');
  ok(/2\.5/.test(t) && / 0\.5 /.test(t1), '다른 배출구에 넣어도 앞 배출구 값은 그대로', [t, t1]);
  const o = await p.evaluate(() => { const o = JSON.parse(localStorage.getItem('suite-results-v2') || '{}'); return (o.batches || []).map(b => [b.stack, b.items.map(i => [i.item, i.text, i.value, i.o2 && i.o2.meas])]); });
  const b1 = o.find(x => x[0] === '#1'), b2 = o.find(x => x[0] === '#2');
  ok(b1 && b1[1].length === 3 && b1[1].some(i => /황화수소/.test(i[0]) && i[1] === '불검출') && b1[1].some(i => /먼지/.test(i[0]) && i[3] === '11.5') && b2 && b2[1][0][1].startsWith('2.5'), '성적서 자리에 배출구별로 들어감', o);
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] });
  await p.click('[data-rd-step="ck"]'); await p.waitForTimeout(400);
  const ck = await p.evaluate(() => [...document.querySelectorAll('.ck-s')].map(x => x.innerText.replace(/\s+/g, ' ')));
  ok(ck.length === 2 && !/미입력/.test(ck[0]) && !/미입력/.test(ck[1]), '검증 단계: 값을 바로 넣은 항목은 미입력이 아님', ck);
  await p.reload(); await p.waitForFunction(() => window.__labTest && document.querySelector('[data-rd-step]'), null, { timeout: 120000 }); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(500);
  ok(await q('#1', '염화수소').inputValue() === '0.512' && await q('#2', '황화수소').inputValue() === '2.5', '다시 열어도 값이 남음');
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`quick: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 900)); process.exit(1); });
