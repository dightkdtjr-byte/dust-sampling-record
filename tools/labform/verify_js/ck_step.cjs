// 단계 나누기 (v2.10): 허가증 대조 → 시료채취·시험기록부 → 검증. 검증 단계가 빠진 값·날짜·파일을 배출구별로 짚는지
//   node verify_js/ck_step.cjs <시험기록부.html> [스크린샷 앞머리]
const { chromium } = require('playwright'); const { pathToFileURL } = require('url'); const path = require('path');
(async () => {
  const b = await chromium.launch(); const p = await b.newPage({ viewport: { width: 1280, height: 900 } }); p.on('dialog', d => d.accept());
  const errs = []; p.on('pageerror', e => errs.push(String(e)));
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 500))); };
  await p.goto(pathToFileURL(path.resolve(process.argv[2])).href + '#test'); await p.waitForFunction(() => window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }, { code: '#2', pages: [2], items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['20'], masterId: 'dust' }] }] };
  await p.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.click('[data-rd-stack="#1"]'); await p.waitForTimeout(300); await p.click('[data-rd-stack="#2"]'); await p.waitForTimeout(300); await p.evaluate(() => window.__labTest.step('in')); await p.waitForTimeout(300);
  const st = () => p.evaluate(() => ({ steps: [...document.querySelectorAll('.rv-stp')].map(x => x.innerText.replace(/\s+/g, ' ').trim() + (x.classList.contains('on') ? '*' : '') + (x.disabled ? '-' : '')), cards: document.querySelectorAll('[data-rd-o]').length, pmc: !!document.querySelector('.pmc'), ck: [...document.querySelectorAll('.ck-s')].map(x => x.innerText.replace(/\s+/g, ' ')), top: (document.querySelector('.ck-top') || {}).innerText || '', home: document.querySelector('#home') ? getComputedStyle(document.querySelector('#home')).display : 'x', strip: !!document.querySelector('[data-rd-o] .rd-tmsw') }));
  let s = await st();
  ok(s.steps.length === 4 && /기본정보/.test(s.steps[1]) && /시료채취/.test(s.steps[2]) && /\*/.test(s.steps[2]) && s.cards === 2 && !s.strip, '입력 단계: 단계 막대 4개 · 배출구 칸 2개 · 대조 줄 없음', s);
  await p.click('[data-rd-step="pm"]'); await p.waitForTimeout(300); s = await st();
  ok(s.pmc && s.home === 'none' && !s.cards, '허가증 대조 단계: 대조표만 보임', s);
  { await p.click('.pmc [data-rd-stack="#2"]'); await p.waitForTimeout(250); await p.click('.pmc [data-rd-stack="#2"]'); await p.waitForTimeout(250); const v2 = await p.evaluate(() => ({ sel: pmView.sel, page: pmView.page }));
    await p.click('.pmc [data-rd-stack="#1"]'); await p.waitForTimeout(250); await p.click('.pmc [data-rd-stack="#1"]'); await p.waitForTimeout(250); const v1 = await p.evaluate(() => ({ sel: pmView.sel, page: pmView.page }));
    ok(v2.sel === '#2' && v2.page === 2 && v1.sel === '#1' && v1.page === 1, '배출구를 체크하면 허가증이 그 배출구 쪽으로 넘어감', [v2, v1]); }
  const h = await p.evaluate(() => [...document.querySelectorAll('.pmc-r:not(.hd)')].map(x => Math.round(x.getBoundingClientRect().height)));
  ok(h.length === 3 && new Set(h).size === 1, '대조표 줄 높이가 모두 같음 (TMS 줄만 커지지 않음)', h);
  await p.click('#rdStepNext'); await p.waitForTimeout(300);
  { const i = await p.evaluate(() => ({ on: (document.querySelector('.rv-stp.on') || {}).innerText || '', n: document.querySelectorAll('#infoPanel').length, in: !!document.querySelector('#round #infoPanel #ip-sample'), chips: document.querySelectorAll('.ri-st [data-rd-use]').length, cards: document.querySelectorAll('[data-rd-o]').length }));
    ok(/기본정보/.test(i.on) && i.n === 1 && i.in && i.chips === 2 && !i.cards, '허가증 대조 「다음」 → 기본정보 단계 (기본정보 칸 · 배출구 고르기)', i);
    await p.fill('#ip-manager', '시험자'); await p.dispatchEvent('#ip-manager', 'input'); await p.dispatchEvent('#ip-manager', 'change'); await p.waitForTimeout(200);
    if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_info.png' }); }
  await p.click('[data-rd-step="in"]'); await p.waitForTimeout(300); await p.click('[data-rd-step="ck"]'); await p.waitForTimeout(400); s = await st();
  ok(s.ck.length === 2 && /고칠 곳/.test(s.top) && /값 없음/.test(s.ck[0]) && /시료채취기록부 파일 없음/.test(s.ck[0]) && /황화수소/.test(s.ck[0]) && s.home === 'none', '검증 단계: 배출구별로 미입력·파일 없음을 짚음', s);
  if (process.argv[3]) await p.screenshot({ path: process.argv[3] + '_ck.png' });
  await p.click('.ck-s .ck-a button'); await p.waitForTimeout(800);
  const en = await p.evaluate(() => ({ hash: location.hash, cls: document.body.classList.contains('rd-pm'), vis: [...document.querySelectorAll('#app > *')].filter(x => getComputedStyle(x).display !== 'none').length }));
  ok(!en.cls && en.vis > 0, '「입력」 → 값 넣는 화면으로 돌아감', en);
  await p.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(600); await p.evaluate(() => window.__labTest.step('ck')); await p.waitForTimeout(400); s = await st();
  ok(s.ck.length === 2, '검증 단계로 다시 가면 대조 줄 그대로', s);
  // 인쇄용: 보이는 시트가 모두 선택됨 (숨긴 「기준」은 빼고), 보통 내려받기는 그대로
  const pr = await p.evaluate(async () => { const T = window.__labTest, f = '시험기록부_황화수소.xlsx', cnt = async u8 => { const z = await JSZip.loadAsync(u8), wb = await z.file('xl/workbook.xml').async('string'); let sel = 0, n = 0; for (const k of Object.keys(z.files)) if (/^xl\/worksheets\/sheet\d+\.xml$/.test(k)) { n++; if (/<sheetView\b[^>]*tabSelected="1"/.test(await z.file(k).async('string'))) sel++; } return { n, sel, hid: (wb.match(/state="hidden"/g) || []).length }; };
    const a = await T.buildFile(f, { print: true }), b = await T.buildFile(f); return { print: await cnt(a), plain: await cnt(b), bytes: Array.from(a) }; });
  ok(pr.print.n === 4 && pr.print.hid === 1 && pr.print.sel === 3 && pr.plain.sel <= 1, '인쇄용 파일: 보이는 시트 3개 모두 선택 · 보통 파일은 그대로', { print: pr.print, plain: pr.plain });
  if (process.argv[3]) require('fs').writeFileSync(process.argv[3] + '_print.xlsx', Buffer.from(pr.bytes));
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`ck_step: 시험 통과 ${pass}/${pass + fail}`); await b.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 700)); process.exit(1); });
