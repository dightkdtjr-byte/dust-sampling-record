// TMS 표시 (v2.8): 허가증에서 TMS로 읽은 물질도 시험기록부를 띄우고, 「빼기」·「다시 넣기」로 고름
//   node verify_js/tms_skip.cjs <시험기록부.html>
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage(); p.on('dialog', d => d.accept());
  const errs = []; p.on('pageerror', e => errs.push(String(e)));
  const ok = [], bad = []; const chk = (c, l, d) => (c ? ok : bad).push(l + (c || d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 300)));
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const P = { id: 'x', tmsv: 2, site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [
    { name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust', tms: true },
    { name: '황산화물(SO2로서)', unit: 'ppm', limits: ['30(12)'], masterId: 'so2', tms: true },
    { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }, { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['20'], masterId: 'dust', tms: true }] }] };
  const st = () => p.evaluate(() => { const i = window.__labTest.info(); return { files: i.files, permit: i.permit, ui: (document.querySelector('.pmc-list') || {}).innerText || '' }; });
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(300); await p.evaluate(() => window.__labTest.step('pm')); await p.waitForTimeout(300);
  let s = await st();
  chk(s.files.includes('시험기록부_먼지.xlsx') && s.files.includes('시험기록부_SOx, CO, NOx.xlsx') && s.permit['시험기록부_먼지.xlsx|2'] === '10(12)', 'TMS로 읽은 먼지·황산화물도 기록부가 뜸', s);
  chk(/TMS/.test(s.ui) && /제외/.test(s.ui), '허가증 대조 단계에 TMS 표시와 「제외」', s.ui);
  await p.click('[data-rd-skip="#1|0"]'); await p.waitForTimeout(300); s = await st();
  chk(!s.files.includes('시험기록부_먼지.xlsx') && !s.permit['시험기록부_먼지.xlsx|2'] && s.files.includes('시험기록부_SOx, CO, NOx.xlsx') && /다시 포함/.test(s.ui), '「빼기」 → 그 물질 기록부만 빠짐', s);
  const kept = await p.evaluate(() => JSON.parse(localStorage.getItem('labform-permit-v1')).stacks[0].items[0].skip);
  chk(kept === true, '뺀 것은 브라우저에 남음');
  await p.click('[data-rd-skip="#1|0"]'); await p.waitForTimeout(300); s = await st();
  chk(s.files.includes('시험기록부_먼지.xlsx') && s.permit['시험기록부_먼지.xlsx|2'] === '10(12)', '「다시 넣기」 → 다시 뜸', s);
  await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(300); await p.click('[data-rd-skip="#2|0"]'); await p.waitForTimeout(300);
  const j2 = await p.evaluate(() => { const r = window.__labTest.rd(); return { cur: r.cur, f1: (r.jobs['#1'] || {}).info, f2: (r.jobs['#2'] || {}).info }; });
  const f2 = j2.cur === '#2' ? (await st()).files : j2.f2.files;
  chk(!f2.includes('시험기록부_먼지.xlsx'), '다른 배출구에서 빼기 → 그 배출구만', { j2: j2.cur, f2 });
  await p.evaluate(P => { delete P.tmsv; window.__labTest.setPermit(P); }, P); const oldT = await p.evaluate(() => JSON.parse(localStorage.getItem('labform-permit-v1')).stacks.flatMap(s => s.items.filter(i => i.tms).map(i => i.name)));
  chk(oldT.length === 0, '예전 판이 읽어 둔 허가증의 TMS 표시는 쓰지 않음', oldT);
  chk(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(ok.map(x => '✔ ' + x).join('\n')); if (bad.length) console.log(bad.map(x => '✖ ' + x).join('\n'));
  console.log(`tms_skip: 시험 통과 ${ok.length}/${ok.length + bad.length}`);
  await b.close(); process.exit(bad.length ? 1 : 0);
})().catch(e => { console.error(e); process.exit(1); });
