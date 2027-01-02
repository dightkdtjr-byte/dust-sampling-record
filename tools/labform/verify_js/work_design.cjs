// 작업 화면 새 틀 (맥 틀 + 토스 글자): 단계마다 큰 제목 하나 · 채운 단추 하나 · 항목 줄 맨 오른쪽 「받기」 · 기록부 미리보기는 옆에서 밀려 나오는 패널
//   패널: 저절로 열리지 않음 · 「보기」로 열림 · 화면을 밀지 않고 덮음 · 바깥 위 막대도 어두워짐 · 계산과정 숫자가 잘리지 않음 · Esc·바깥 누름·단계 이동으로 닫힘
//   1280×800 과 1920×1080 에서 옆으로 넘치지 않음 · 위 막대 56px, 일하는 자리는 회색 바탕 위의 흰 판 하나(둘레 10px, 안쪽 32px)
//   node verify_js/work_design.cjs <LABVAULT.html> [화면 저장할 폴더/앞글자]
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
    const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
    await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
    await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('.pmc-pick[data-rd-stack="#2"]'); await p.waitForTimeout(300);
    const look = () => f.evaluate(() => { const vis = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 && getComputedStyle(e).visibility !== 'hidden'; }, R = document.getElementById('round'), h = R.querySelector('.rv-h1'), cs = getComputedStyle(h);
      const fills = [...document.querySelectorAll('.rv-b.pri, .btn.fill')].filter(vis).map(e => e.textContent.trim()), ft = R.querySelector('.pmc-ft'), fr = ft ? ft.getBoundingClientRect() : null;
      return { step: R.dataset.step, h1: h.textContent, size: parseFloat(cs.fontSize), weight: +cs.fontWeight, fills, over: document.documentElement.scrollWidth - document.documentElement.clientWidth, ftBottom: fr ? Math.round(innerHeight - fr.bottom) : null, w: Math.round(R.getBoundingClientRect().width), x: Math.round(h.getBoundingClientRect().left) }; });
    const bar = await p.evaluate(() => { const m = document.querySelector('.mtop').getBoundingClientRect(), fr = document.querySelector('.frame[data-app="labform"]').getBoundingClientRect(); return { h: Math.round(m.height), top: Math.round(fr.top), here: (document.querySelector('#crumb .here') || {}).textContent || '' }; });
    ok(bar.h === 56 && bar.top === 56 && /측정|분석 전/.test(bar.here), '위 막대는 첫 화면과 같은 56px, 작업 화면은 그 바로 아래', bar);
    const s1 = await look(); await snap('_1pm');
    ok(s1.step === 'pm' && s1.h1 === '가람산업(주)' && s1.size === 36 && s1.weight >= 800, '1단계: 제목은 업체명 (36px)', s1);
    ok(s1.fills.length === 1 && s1.fills[0] === '다음' && s1.over <= 0 && s1.ftBottom === 10, '1단계: 채운 단추는 「다음」 하나, 아래 막대는 흰 판 아래 끝(바탕 10px), 옆으로 넘치지 않음', s1);
    await f.click('#rdStepNext'); await p.waitForTimeout(400); const s2 = await look(); await snap('_2info');
    const inf = await f.evaluate(() => ({ labels: [...document.querySelectorAll('#infoPanel .field label')].map(l => l.textContent.trim()), ex: !!document.querySelector('[data-repno-ex]'), dot: /·/.test([...document.querySelectorAll('#infoPanel .field .hint')].map(e => e.textContent).join('')), hgt: Math.round(document.querySelector('#ip-client').getBoundingClientRect().height), bg: getComputedStyle(document.querySelector('#ip-client')).backgroundColor }));
    ok(s2.step === 'info' && s2.h1 === '가람산업(주)' && s2.fills.join() === '만들기' && s2.over <= 0 && s2.x === s1.x && s1.x === 42, '2단계: 1단계와 같은 왼쪽 선(바탕 10px + 판 안쪽 32px), 채운 단추는 「만들기」 하나', s2);
    ok(!inf.labels.includes('담당') && inf.ex && !inf.dot && inf.hgt >= 40 && inf.bg === 'rgb(243, 243, 243)', '2단계: 담당 칸 없음, 성적서 번호 예시 넣기 있음, 칸은 40px 넘고 테두리 없는 회색 면, 안내 글에 가운뎃점 없음', inf);
    await f.fill('#ip-repno', 'MAMO-2026-29'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300); await f.click('#rdInfoSave');
    for (let i = 0; i < 100; i++) { if (await f.evaluate(() => (document.getElementById('round') || { dataset: {} }).dataset.step === 'in' && document.querySelectorAll('[data-rd-o] .rv-r:not(.hd)').length >= 4).catch(() => false)) break; await p.waitForTimeout(500); }
    await p.waitForTimeout(5000); await f.evaluate(() => rdUse('#1')); await p.waitForTimeout(800);
    const s3 = await look(); await snap('_3in');
    const rows = await f.evaluate(() => [...document.querySelectorAll('[data-rd-o="#1"] .rv-r:not(.hd)')].map(r => { const g = r.querySelector('[data-rd-get]').getBoundingClientRect(), rr = r.getBoundingClientRect(), xs = [...r.querySelectorAll('button, input')].map(e => e.getBoundingClientRect().right), n = r.querySelector('.rv-c1').getBoundingClientRect(), q = r.querySelector('.rv-qi').getBoundingClientRect(), l = r.querySelector('.rv-c3').getBoundingClientRect();
      return { last: Math.round(g.right) >= Math.round(Math.max(...xs)), edge: Math.round(rr.right - g.right), h: Math.round(rr.height), qh: Math.round(q.height), under: !l.height || l.top >= n.bottom - 1, see: !!r.querySelector('.rv-see[data-fb-pv]'), hd: getComputedStyle(document.querySelector('[data-rd-o="#1"] .rv-r.hd')).display }; }));
    ok(s3.step === 'in' && s3.h1 === '가람산업(주)' && s3.fills.join() === '검증' && s3.over <= 0 && s3.ftBottom === 10, '3단계: 큰 제목, 채운 단추는 「검증」 하나, 옆으로 넘치지 않음', s3);
    ok(rows.length === 3 && rows.every(r => r.last && r.edge <= 1 && r.h >= 64 && r.qh >= 40 && r.under && r.see), '3단계: 항목 줄은 넉넉하게(64px 넘게), 값 칸 40px, 허가배출기준은 이름 아래, 맨 오른쪽은 「받기」, 줄마다 「보기」', rows);
    const pv0 = await f.evaluate(() => ({ on: document.body.classList.contains('rd-pvon'), pad: getComputedStyle(document.body).paddingRight }));
    ok(!pv0.on && pv0.pad === '0px', '미리보기 패널은 저절로 열리지 않음', pv0);
    const before = await f.evaluate(() => Math.round(document.querySelector('.rv-h1').getBoundingClientRect().left));
    await f.click('[data-rd-o="#1"] .rv-r:not(.hd) .rv-see'); await f.waitForSelector('#rdPv .pv-page .sd', { timeout: 60000 }); await p.waitForTimeout(900); await snap('_3in_sheet');
    const pv1 = await f.evaluate(() => { const e = document.getElementById('rdPv'), r = e.getBoundingClientRect(); return { on: document.body.classList.contains('rd-pvon'), pos: getComputedStyle(e).position, left: Math.round(r.left), right: Math.round(innerWidth - r.right), w: Math.round(r.width), pad: getComputedStyle(document.body).paddingRight, h1: Math.round(document.querySelector('.rv-h1').getBoundingClientRect().left), ti: (e.querySelector('.rp-ti b') || {}).textContent || '', tabs: [...e.querySelectorAll('.pv-tab')].map(t => t.textContent.trim()), acts: [...e.querySelectorAll('.rp-a')].map(t => t.textContent.trim()), dim: window.parent.document.body.classList.contains('lv-dim') }; });
    ok(pv1.on && pv1.pos === 'fixed' && pv1.right === 0 && pv1.left > 300 && pv1.w >= 560 && pv1.pad === '0px' && pv1.h1 === before, '「보기」 → 패널이 오른쪽에서 나와 화면을 덮음 (뒤 화면은 밀리지 않음)', { pv1, before });
    ok(/시험기록부$/.test(pv1.ti) && pv1.tabs.includes('계산과정') && pv1.acts.join() === '인쇄,엑셀 받기' && pv1.dim, '패널: 제목 「항목 시험기록부」, 시트 탭, 인쇄·엑셀 받기, 바깥 위 막대도 어두워짐', pv1);
    await f.click('#rdPv .pv-tab:last-child'); await p.waitForTimeout(2500); await snap('_3in_calc');
    const calc = await f.evaluate(() => { const box = document.getElementById('pvBox'), pg = box.querySelector('.pv-page'), cut = [...pg.querySelectorAll('.sc')].filter(d => /\d\.\d{3,}/.test(d.textContent) && !d.classList.contains('w') && d.scrollWidth > d.clientWidth + 1).length, nums = [...pg.querySelectorAll('.sc')].filter(d => /^\s*-?\d+\.\d{3,}\s*$/.test(d.textContent)), clip = nums.filter(d => d.scrollWidth > d.clientWidth + 1 && getComputedStyle(d).overflow !== 'visible').length;
      return { n: nums.length, cut, clip, fits: Math.round(pg.getBoundingClientRect().width) <= Math.round(box.clientWidth) }; });
    ok(calc.n > 0 && !calc.cut && !calc.clip && calc.fits, '계산과정: 소수 셋째 자리 넘는 긴 숫자가 잘리지 않고, 시트가 패널 너비에 맞음', calc);
    await p.keyboard.press('Escape'); await f.evaluate(() => document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))); await p.waitForTimeout(500);
    const pv2 = await f.evaluate(() => ({ on: document.body.classList.contains('rd-pvon'), dim: window.parent.document.body.classList.contains('lv-dim') }));
    ok(!pv2.on && !pv2.dim, 'Esc 로 닫힘 (어두운 바탕도 걷힘)', pv2);
    await f.click('[data-rd-o="#1"] .rv-r:not(.hd) .rv-see'); await f.waitForSelector('#rdPv .pv-page .sd', { timeout: 60000 }); await p.waitForTimeout(500);
    await f.click('.rv-h1', { position: { x: 4, y: 4 }, force: true }); await p.waitForTimeout(500);
    ok(!(await f.evaluate(() => document.body.classList.contains('rd-pvon'))), '패널 밖을 누르면 닫힘');
    await f.click('[data-rd-o="#1"] .rv-r:not(.hd) .rv-see'); await f.waitForSelector('#rdPv .pv-page .sd', { timeout: 60000 }); await p.waitForTimeout(500);
    await f.evaluate(() => rdSetStep('ck')); await f.evaluate(() => document.querySelector('[data-rd-step="ck"]').click()); await p.waitForTimeout(1500); const s4 = await look(); await snap('_4ck');
    const ck = await f.evaluate(() => ({ on: document.body.classList.contains('rd-pvon'), dot: /·/.test([...document.querySelectorAll('.ck-sum')].map(e => e.textContent).join('')), n: document.querySelectorAll('.ck-r').length }));
    ok(s4.step === 'ck' && s4.h1 === '가람산업(주)' && s4.fills.join() === '성적서' && s4.over <= 0 && !ck.on && !ck.dot && ck.n === 4, '4단계: 단계를 옮기면 패널이 닫힘, 채운 단추는 「성적서」 하나, 요약 글에 가운뎃점 없음', { s4, ck });
    await f.evaluate(() => rdSetStep('rep')); let rp = null;
    for (let i = 0; i < 60; i++) { await p.waitForTimeout(500); rp = await p.evaluate(() => { const r = document.querySelector('.frame[data-app="report"]'), l = document.querySelector('.frame[data-app="labform"]'), d = r.contentDocument, q = s => d.querySelector(s), vis = e => !!e && e.getBoundingClientRect().height > 10; if (!document.body.classList.contains('rept') || !vis(q('.editor'))) return null;
      const bs = [...d.querySelectorAll('button')].filter(vis), fills = bs.filter(x => getComputedStyle(x).backgroundColor === 'rgb(31, 107, 58)').map(x => x.textContent.trim()), h1 = l.contentDocument.querySelector('.rv-h1').getBoundingClientRect(), eh = [...d.querySelectorAll('h1')].find(vis).getBoundingClientRect(), ins = [...d.querySelectorAll('.editor .panel input:not([type=checkbox]):not([type=radio]):not([type=file]), .editor .panel select')].filter(vis);
      const mp = getComputedStyle(d.querySelector('main')), pp = getComputedStyle(d.querySelector('.editor .panel'));
      return { fills, align: Math.round(l.getBoundingClientRect().left + h1.left - r.getBoundingClientRect().left - eh.left), n: ins.length, pad: [mp.paddingLeft, mp.paddingRight, pp.paddingLeft, pp.paddingRight].join(), radius: getComputedStyle(bs[0]).borderRadius, over: d.documentElement.scrollWidth - d.documentElement.clientWidth, top: Math.round(r.getBoundingClientRect().top - l.getBoundingClientRect().bottom) }; }).catch(() => null); if (rp) break; }
    await p.waitForTimeout(1200); await snap('_5rep');
    ok(rp && rp.fills.join() === '저장' && Math.abs(rp.align) <= 1 && rp.radius === '8px' && rp.over <= 0 && Math.abs(rp.top) < 3, '5단계: 성적서 틀도 같은 단추(모서리 8px, 채운 것은 「저장」 하나), 큰 제목과 성적서 본문이 같은 왼쪽 선', rp);   // 제목 위치가 단계마다 같은지는 home_state 가 봄
    ok(rp && rp.n >= 90 && rp.pad === '32px,32px,0px,0px', '5단계: 성적서 입력 칸 수는 그대로 · 상자 대신 선 (틀 좌우 여백 32px, 상자 안쪽 여백 없음)', rp && { n: rp.n, pad: rp.pad });   // 엑셀 한 장 맞춤은 rep_xlsx_fit
    await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(800);
    for (const [hash, name, h1] of [['#qa', '_6qa', 'QA/QC'], ['#std', '_7std', '표준물질']]) {
      await p.evaluate(h => { location.hash = h; }, hash); await p.waitForTimeout(1800); await snap(name);
      const q = await f.evaluate(() => { const h = document.querySelector('.qa-hd h1'), cs = getComputedStyle(h), pg = document.querySelector('.qapage'); return { h1: h.textContent, size: parseFloat(cs.fontSize), weight: +cs.fontWeight, border: getComputedStyle(pg).borderTopWidth, over: document.documentElement.scrollWidth - document.documentElement.clientWidth, fills: [...document.querySelectorAll('.btn.fill')].filter(e => e.getBoundingClientRect().height > 0).length }; });
      ok(q.h1 === h1 && q.size === 36 && q.weight >= 800 && q.border === '0px' && q.over <= 0 && q.fills === 0, `${h1}: 같은 제목 크기(36px), 상자 없이, 옆으로 넘치지 않음`, q);
    }
    await p.evaluate(() => { location.hash = '#work'; }); await p.waitForTimeout(1200);
    await p.setViewportSize({ width: 1920, height: 1080 }); await p.waitForTimeout(1200); await f.evaluate(() => rdSetStep('in')); await p.waitForTimeout(900); const w3 = await look(); await snap('_3in_1920');
    const mid = await f.evaluate(() => { const r = document.getElementById('round').getBoundingClientRect(), fin = document.getElementById('rdFin'), l = fin ? fin.getBoundingClientRect().right : 0; return { gapL: Math.round(r.left - l), gapR: Math.round(innerWidth - r.right), body: Math.round(document.querySelector('[data-rd-o]').getBoundingClientRect().left - l), bw: Math.round(document.querySelector('[data-rd-o]').getBoundingClientRect().width), w: Math.round(r.width) }; });
    ok(w3.over <= 0 && mid.gapL === 32 && mid.gapR === 42 && mid.body === 32 && mid.bw === mid.w && w3.ftBottom === 10, '1920×1080: 폴더 칸 옆 같은 왼쪽 선(32px), 본문은 흰 판 오른쪽 끝까지(안쪽 32px), 옆으로 넘치지 않음', { w3, mid });
    ok(!errs.length, '화면 오류 없음', errs);
  } catch (e) { fail++; console.log('  ✕ 시험이 중간에 멈춤 · ' + String(e && e.stack || e).slice(0, 700)); }
  console.log(`work_design: 시험 통과 ${pass}/${pass + fail}`);
  await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})();
