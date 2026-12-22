const { chromium } = require('playwright'); const { pathToFileURL } = require('url');
const [html, shot] = process.argv.slice(2);
let pass = 0, fail = 0; const ok = (c, m) => { if (c) pass++; else { fail++; console.log('  ✕', m); } };
const P = { site: '견본산업(주)', permitNo: '', fileName: '허가증(견본).pdf', periods: [], stacks: [
  { code: '#1', items: [{ name: '먼지', unit: 'mg/Sm3', masterId: 'dust', limits: ['30(12)'] }, { name: '황산화물', unit: 'ppm', masterId: 'so2', limits: ['100(12)'] }] },
  { code: '#2', items: [{ name: '구리화합물', unit: 'mg/Sm3', masterId: 'cu', limits: ['4'] }, { name: '염화수소', unit: 'ppm', masterId: 'hcl', limits: ['4'] }] },
  { code: '#3', items: [{ name: '암모니아', unit: 'ppm', masterId: 'nh3', limits: ['30'] }] }] };
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1280, height: 900 }, deviceScaleFactor: 1 });
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); }); p.on('dialog', d => d.accept());
  const url = pathToFileURL(html).href;
  await p.goto(url + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 });
  ok(await p.$('#rdPermitDrop') !== null, '처음: 허가증 넣는 칸');
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
  ok((await p.$$eval('[data-rd-stack]', xs => new Set(xs.map(x => x.dataset.rdStack)).size)) === 3, '배출구 3개 고르는 단추');
  await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(800); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(800); await p.evaluate(() => window.__labTest.step('in')); await p.waitForTimeout(300);
  let rd = await p.evaluate(() => window.__labTest.rd());
  ok(JSON.stringify(rd.stacks) === '["#1","#2"]' && rd.cur === '#1', '배출구 #1·#2 고름, 지금 #1 ' + JSON.stringify([rd.stacks, rd.cur]));
  const rowsOf = async code => p.$$eval(`.rd-stack`, (els, code) => { const el = els.find(e => e.querySelector('.rd-sh b').textContent === code); return el ? [...el.querySelectorAll('.rv-r:not(.hd) .rv-c1')].map(td => td.textContent) : null; }, code);
  const r1 = await rowsOf('#1'), r2 = await rowsOf('#2');
  console.log('  #1', r1, '#2', r2);
  ok(r1 && r1.some(x => /먼지/.test(x)) && r1.some(x => /SOx|황산화물/.test(x)), '#1 기록부: 먼지·SOx');
  ok(r2 && r2.some(x => /금속/.test(x)) && r2.some(x => /염화수소/.test(x)), '#2 기록부: 중금속·염화수소');
  // #2 의 염화수소 값 넣기 → 지금 배출구 #2
  await p.click('.rd-stack:nth-of-type(2) [data-f="시험기록부_염화수소.xlsx"]').catch(async () => { await p.click('[data-rd-entry="#2"][data-f="시험기록부_염화수소.xlsx"]'); });
  await p.waitForSelector('.entry [data-ec]'); await p.waitForTimeout(500);
  rd = await p.evaluate(() => window.__labTest.rd()); ok(rd.cur === '#2', '값 넣기 누르면 그 배출구로: ' + rd.cur);
  ok(/#2/.test(await p.$eval('.ent-job', e => e.textContent)), '값 넣기 화면에 #2');
  const c0 = await p.$eval('.entry [data-ec]', e => e.dataset.ec);
  await p.fill(`[data-ec="${c0}"]`, '20.5'); await p.press(`[data-ec="${c0}"]`, 'Tab'); await p.waitForTimeout(1500);
  // 처음으로 → #1 로 바꾸고 #1 먼지 값 넣기
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(800);
  await p.click('[data-rd-entry="#1"][data-f="시험기록부_먼지.xlsx"]'); await p.waitForSelector('.entry [data-ec]'); await p.waitForTimeout(500);
  rd = await p.evaluate(() => window.__labTest.rd()); ok(rd.cur === '#1', '#1 로 바뀜');
  const d0 = await p.$eval('.entry [data-ec]', e => e.dataset.ec);
  ok(await p.$eval(`[data-ec="${d0}"]`, e => e.value) === '', '#1 먼지 칸은 비어 있음 (#2 값이 섞이지 않음)');
  await p.fill(`[data-ec="${d0}"]`, '1.234'); await p.press(`[data-ec="${d0}"]`, 'Tab'); await p.waitForTimeout(1500);
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(1200);
  rd = await p.evaluate(() => window.__labTest.rd());
  const v2 = JSON.stringify(rd.jobs['#2'].entry.wb['시험기록부_염화수소.xlsx'].vals), v1 = JSON.stringify(rd.jobs['#1'].entry.wb['시험기록부_먼지.xlsx'].vals);
  ok(/20\.5/.test(v2) && !/1\.234/.test(v2), '#2 값 따로 저장 ' + v2);
  ok(/1\.234/.test(v1) && !/20\.5/.test(v1), '#1 값 따로 저장 ' + v1);
  ok(rd.jobs['#1'].info.stack === '#1' && rd.jobs['#2'].info.stack === '#2', '배출구별 기본정보');
  ok(Object.keys(rd.jobs['#2'].info.permit).length > 0, '#2 허가배출기준 들어감');
  // 다시 열어도 회차 그대로
  await p.goto('about:blank'); await p.goto(url + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.calcNow, null, { timeout: 120000 }); await p.waitForTimeout(1500);
  rd = await p.evaluate(() => window.__labTest.rd());
  ok(rd && rd.stacks.length === 2 && rd.cur === '#1', '다시 연 뒤 회차 그대로');
  ok((await rowsOf('#2') || []).length >= 2, '다시 연 뒤 #2 표');
  if (shot) { await p.waitForTimeout(3000); await p.screenshot({ path: shot, fullPage: false }); const el = await p.$('#round'); if (el) await el.screenshot({ path: shot.replace('.png', '_round.png') }); }
  // #3 빼고 넣기 (배출구는 허가증 대조 단계에서 고름)
  await p.evaluate(() => window.__labTest.step('pm')); await p.waitForTimeout(400);
  await p.click('[data-rd-stack="#3"]'); await p.waitForTimeout(600); rd = await p.evaluate(() => window.__labTest.rd()); ok(rd.stacks.includes('#3'), '#3 더함');
  await p.click('[data-rd-stack="#3"]'); await p.waitForTimeout(600); rd = await p.evaluate(() => window.__labTest.rd()); ok(!rd.stacks.includes('#3'), '#3 뺌');
  ok(!errs.length, '콘솔 오류 없음: ' + errs.slice(0, 3).join(' | '));
  console.log(`round: ${fail ? '시험 실패' : '시험 통과'} ${pass}/${pass + fail}`);
  await b.close();
})().catch(e => { console.error('중단', e); process.exit(2); });
