// LABVAULT 안에서: 채취일을 바꾸면 허가배출기준이 그 시기 값으로 (손으로 고친 값·연도 치는 동안은 그대로) · 값 넣기 화면의 탭·링크 · 「하나씩 고르기」
//   node verify_js/day_limit.cjs <LABVAULT.html> [화면 저장할 폴더/앞글자]
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const [html, shot] = process.argv.slice(2);
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1280, height: 800 } }); const p = await ctx.newPage();
  let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else { fail++; console.log('  ✕ ' + m + (x !== undefined ? ' · ' + JSON.stringify(x).slice(0, 600) : '')); } };
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  const snap = async n => { if (shot) await p.screenshot({ path: `${shot}${n}.png` }); };
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  try {
    await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault');
    await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); });
    await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(1500);
    await p.evaluate(() => { location.hash = '#work'; });
    let f = null; for (let i = 0; i < 120 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
    const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [{ label: '2025.1.1. 부터', start: '2025-01' }, { label: '2027.1.1. 부터', start: '2027-01' }], stacks: ['#1', '#2'].map(code => ({ code, items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)', '8(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5', '3'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3', '3'], masterId: 'hcl' }] })) };
    await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
    await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('.pmc-pick[data-rd-stack="#2"]'); await p.waitForTimeout(300);
    await f.evaluate(() => rdUse('#1')); await f.click('#rdStepNext'); await p.waitForTimeout(400);
    const lim = () => f.evaluate(() => { const q = (I, re) => Object.entries(I.permit).filter(([k]) => re.test(k.normalize('NFC'))).map(x => x[1])[0]; return { d: q(info, /먼지/), h: q(info, /황화수소/), c: q(info, /염화수소/), box: (document.querySelector('#infoPanel .lims') || {}).textContent || '', src: info.src, day: info.sample }; });
    const day = v => f.evaluate(v => { if (document.activeElement) document.activeElement.blur(); rdSetMeta(RD.cur, { sample: v }); }, v);
    await day('2026-12-20'); await p.waitForTimeout(300); const a = await lim();
    ok(a.d === '10(12)' && a.h === '5' && a.c === '3', '2026-12-20 채취: 앞 시기 기준', a);
    await day('2027-01-05'); await p.waitForTimeout(300); const c = await lim(); await snap('_day');
    ok(c.d === '8(12)' && c.h === '3' && c.c === '3' && /8\(12\)/.test(c.box) && /2027/.test(c.src), '2027-01-05 채취: 뒤 시기 기준으로 바뀌고 화면 줄도 바뀜', c);
    await f.evaluate(() => { const k = Object.keys(info.permit).find(k => /먼지/.test(k.normalize('NFC'))); info.permit[k] = '9(12)'; saveInfo(); });
    await day('2026-12-20'); await p.waitForTimeout(300); const e = await lim();
    ok(e.d === '9(12)' && e.h === '5', '손으로 고친 먼지 9(12)는 그대로, 황화수소만 앞 시기 값', e);
    await f.evaluate(() => { const k = Object.keys(info.permit).find(k => /먼지/.test(k.normalize('NFC'))); info.permit[k] = '10(12)'; saveInfo(); });
    // 값을 넣은 뒤 날짜를 바꾸면 결과 판정도 새 기준으로
    await f.click('#rdInfoSave'); for (let i = 0; i < 100; i++) { if (await f.evaluate(() => (document.getElementById('round') || { dataset: {} }).dataset.step === 'in' && document.querySelectorAll('[data-rd-o] .rv-r:not(.hd)').length >= 4).catch(() => false)) break; await p.waitForTimeout(300); }
    await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(800);
    const h2s = await f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] input[data-rd-q]')].map(x => x.dataset.rdQ).find(k => /황화수소/.test(k.normalize('NFC'))));
    const Q = `[data-rd-o="#1"] input[data-rd-q=${JSON.stringify(h2s)}]`; await f.fill(Q, '4.2'); await f.press(Q, 'Tab');
    const row = () => f.evaluate(k => { const x = [...document.querySelectorAll('[data-rd-o="#1"] input[data-rd-q]')].find(x => x.dataset.rdQ === k); return x ? x.closest('.rv-r').innerText.replace(/\s+/g, ' ') : ''; }, h2s);
    const till = async re => { let t = ''; for (let i = 0; i < 60; i++) { t = await row(); if (re.test(t)) return t; await p.waitForTimeout(500); } return t; };
    // 날짜를 자판으로: 연도를 치는 동안(0002…)은 바뀌지 않음
    await f.evaluate(() => { const e = document.querySelector('[data-rd-when^="#1|"]'); for (const v of ['0002-01-05', '0020-01-05', '0202-01-05']) { e.value = v; for (const t of ['input', 'change']) e.dispatchEvent(new Event(t, { bubbles: true })); } }); await p.waitForTimeout(500); const mid = await lim();
    ok(mid.d === '10(12)' && mid.h === '5' && mid.day === '2026-12-20', '연도를 치는 동안은 그대로', mid); await f.evaluate(() => render());
    const r1 = await till(/4\.2/); ok(/4\.2/.test(r1) && !/초과/.test(r1), '황화수소 4.2, 기준 5: 초과 아님', r1);
    await f.click('.rv-stp[data-rd-step="info"]'); await p.waitForTimeout(400); await day('2027-01-05'); await p.waitForTimeout(300); await f.click('.rv-stp[data-rd-step="in"]'); await p.waitForTimeout(500);
    const r2 = await till(/초과/); ok(/초과/.test(r2) && /3/.test(r2), '채취일을 2027-01-05 로: 기준 3, 「초과」로 바뀜', r2);
    { const cr = await p.evaluate(() => document.querySelector('#crumb').innerText), first = await f.evaluate(() => rdDates()[0]); ok(cr.includes(first.slice(2).split('-').join('. ') + '.') && /측정/.test(cr), '위 경로 줄의 날짜 = 지금 채취일(첫날부터, 여러 날이면 끝날까지)', [cr, first]); }
    // 값 넣기 화면의 탭
    await f.evaluate(k => openEntry(k), await f.evaluate(k => k.split('|')[1], h2s)); await p.waitForTimeout(1200);
    const inn = async () => ({ frames: p.frames().length, vault: await f.evaluate(() => !!document.querySelector('#vault')).catch(() => 'x'), hash: await f.evaluate(() => decodeURIComponent(location.hash).normalize('NFC')).catch(() => 'x'), lab: await f.evaluate(() => !!window.__labTest).catch(() => false) });
    const n0 = p.frames().length;
    for (const nm of ['미리보기', '기준']) { await f.locator('a[href^="#f="]', { hasText: nm }).first().click(); await p.waitForTimeout(1500); const x = await inn(); ok(x.lab && x.vault === false && /황화수소/.test(x.hash) && x.frames === n0, `값 넣기 화면의 「${nm}」 탭이 그 화면을 엶 (첫 화면이 안에 또 열리지 않음)`, x); await snap('_tab_' + (nm === '기준' ? 'std' : 'pv')); }
    const ed = f.locator('a[href="#editions"]').first(); if (await ed.count()) { await ed.click(); await p.waitForTimeout(800); } const x3 = await inn(); ok(x3.lab && x3.vault === false && x3.hash === '#editions', '「개정 이력 보기」 링크', x3);
    // 하나씩 고르기
    await f.evaluate(() => { location.hash = ''; }); await p.waitForTimeout(500);
    await p.evaluate(() => dlDo('pick')); await p.waitForTimeout(1200); await snap('_one');
    const one = await f.evaluate(() => ({ n: document.querySelectorAll('.onel [data-dl]').length, first: [...document.querySelectorAll('.onel > div')].slice(0, 4).map(e => e.innerText.replace(/\s+/g, ' ')), vis: !!document.querySelector('.onel [data-dl]') && document.querySelector('.onel [data-dl]').getBoundingClientRect().height > 0 }));
    ok(one.n === 19 && one.vis && one.first.slice(0, 3).every(t => /#1 측정 물질/.test(t)) && !/측정 물질/.test(one.first[3]), '「하나씩 고르기」: 측정 중에도 19종이 창으로, 이번 측정 물질이 위', one);
    if (one.n) { const [dl] = await Promise.all([p.waitForEvent('download', { timeout: 60000 }), f.click('.onel > div:nth-child(1) [data-dl]')]); const by = fs.readFileSync(await dl.path()), tx = await f.evaluate(() => document.body.innerText.includes('먼지 기록부를 내려받았습니다')); ok(by.slice(0, 2).toString() === 'PK' && by.length > 20000 && by.includes('xl/workbook.xml') && tx, '「받기」로 그 기록부 엑셀 하나만 내려받음', [by.length, tx]); }   // 틀 안 blob 은 시험 브라우저가 이름을 download 로 알려 줌
    ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  } catch (e) { ok(false, '시험이 끝까지 돌지 못함', String(e).slice(0, 500)); }
  console.log(`day_limit: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})();
