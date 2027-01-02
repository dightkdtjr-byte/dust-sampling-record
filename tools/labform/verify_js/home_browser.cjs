// LABVAULT 첫 화면 = 파일 브라우저 (3분할: 왼쪽 칸 · 파일 목록 · 미리보기)
//   연결 전 「폴더 연결」 한 가지 · 왼쪽 칸(진행 중인 측정·폴더 나무·메뉴) · 목록에서 폴더를 고르면 측정 요약과 「이어서 하기」 · 파일을 고르면 내용(엑셀 시트·글·그림·PDF)
//   뒤로·앞으로 · 왼쪽 칸 접기(PC마다 기억) · 좁은 화면에서는 미리보기가 아래로
//   node verify_js/home_browser.cjs <LABVAULT.html> [화면 저장할 폴더/앞글자]
require('./_at.cjs');
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const [html, shot] = process.argv.slice(2);
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else { fail++; console.log('  ✕ ' + m + (x !== undefined ? ' · ' + JSON.stringify(x).slice(0, 600) : '')); } };
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  const snap = async n => { if (shot) await p.screenshot({ path: `${shot}${n}.png` }); };
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  try {
    await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault');
    await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); localStorage.clear(); });
    await p.reload(); await p.waitForSelector('#vault'); await p.waitForTimeout(600);
    // ① 연결 전: 같은 틀 안에 「폴더 연결」 한 가지만
    const s0 = await p.evaluate(() => { const vis = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0 && getComputedStyle(e).visibility !== 'hidden'; }, fw = document.querySelector('#fw');
      return { dock: fw.classList.contains('dock') && fw.classList.contains('off') && !fw.hidden, fills: [...document.querySelectorAll('.btn.fill')].filter(vis).map(e => e.textContent.trim()), h: document.querySelector('#vault h2').textContent, side: vis(document.querySelector('.side')), nd: vis(document.querySelector('#newDrop')), tools: ['#fwQ', '.fw-vs', '[data-fw-do="new"]'].filter(q => vis(document.querySelector('#fw ' + q))), txt: document.body.innerText, w: fw.getBoundingClientRect().width, sw: document.querySelector('.side').getBoundingClientRect().width }; });
    ok(s0.dock && s0.fills.join() === '폴더 연결' && /공유 폴더를 연결하세요/.test(s0.h), '① 연결 전: 채운 단추는 「폴더 연결」 하나', s0.fills);
    ok(s0.side && s0.nd && !s0.tools.length && Math.abs(s0.w + s0.sw - 1440) < 2, '① 같은 틀(왼쪽 칸·위 막대) · 「새 측정」은 남고 검색·보기·새 폴더는 숨김', s0.tools);
    ok(!/서버/.test(s0.txt) && !/!/.test(s0.txt.replace(/LABVAULT/g, '')), '① 화면 글에 「서버」·느낌표 없음', (s0.txt.match(/.{0,12}(서버|!).{0,12}/) || [])[0]);
    await snap('off');
    await p.click('#vault [data-vault]'); await p.waitForFunction(() => !document.querySelector('#vault') && document.querySelector('.srvline .vt').textContent === '연결됨', null, { timeout: 30000 });
    // 측정 하나 만들기 (배출구 둘) + 그 밖의 파일
    await p.evaluate(() => { location.hash = '#work'; });
    let f = null; for (let i = 0; i < 160 && !f; i++) { for (const x of p.frames()) { if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; } if (!f) await p.waitForTimeout(500); }
    const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '염화수소', unit: 'ppm', limits: ['3'], masterId: 'hcl' }] }, { code: '#2', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10'], masterId: 'dust' }] }] };
    await f.evaluate(P => { window.__labTest.setPermit(P); }, P); await p.waitForTimeout(500);
    await f.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(300); await f.click('.pmc-pick[data-rd-stack="#2"]'); await p.waitForTimeout(300); await f.click('#rdStepNext'); await p.waitForTimeout(300);
    await f.click('.ri-st [data-rd-use="#1"]'); await p.waitForTimeout(500); await f.fill('#ip-repno', 'MAMO-2026-29'); await f.dispatchEvent('#ip-repno', 'input'); await f.dispatchEvent('#ip-repno', 'change'); await p.waitForTimeout(300); await f.click('#rdInfoSave');
    let made = false; for (let i = 0; i < 80 && !made; i++) { await p.waitForTimeout(500); made = await p.evaluate(async () => { try { const r = await navigator.storage.getDirectory(), y = await r.getDirectoryHandle('2026'); let n = 0; for await (const [nm, h] of y.entries()) { if (!/가람산업/.test(nm)) continue; try { const d = await (await h.getDirectoryHandle('시험기록부')).getDirectoryHandle('_프로그램용'); await d.getFileHandle('측정.json'); for await (const [k, x] of (await h.getDirectoryHandle('시험기록부')).entries()) if (x.kind === 'directory' && /^\d+\./.test(k)) n++; } catch (e) {} } return n >= 3; } catch (e) { return false; } }); }
    ok(made, '준비: 측정 폴더 둘과 항목 폴더가 만들어짐'); await f.waitForFunction(() => !SHV.busy && !SHV.pending); await require('./_sp_make.cjs').blank(f);
    await p.evaluate(async () => { const r = await navigator.storage.getDirectory(), g = await r.getDirectoryHandle('기타', { create: true }); const put = async (n, d) => { const w = await (await g.getFileHandle(n, { create: true })).createWritable(); await w.write(d); await w.close(); };
      await put('메모.txt', '오설록이 남긴 글\n둘째 줄'); await put('그림.png', Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), c => c.charCodeAt(0)));
      await put('허가증.pdf', '%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj 2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj 3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 200 200]>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF'); await put('알수없음.bin', 'x');
      const w = document.querySelector('iframe[data-app="report"]').contentWindow, d = new Date(Date.now() + 5 * 864e5), iso = new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
      await w.__lvPutReport({ report: { id: 'hb1', issueNo: 'LV-26-077', stackName: '(주)가나다 #3', client: '(주)가나다', pages: [{ id: 'p1', sampleDate: iso }], items: [], updatedAt: new Date().toISOString() } }); await schedLoad(); });
    await p.evaluate(() => { location.hash = ''; }); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]', { timeout: 30000 }); await p.waitForTimeout(800);
    // ② 3분할 · 왼쪽 칸
    const s1 = await p.evaluate(() => { const R = q => document.querySelector(q).getBoundingClientRect(), side = R('.side'), main = R('#fwMain'), pv = R('#fwPv');
      return { order: side.right <= main.left + 1 && main.right <= pv.left + 1 && pv.right > 1400, view: FW.view, rows: [...document.querySelectorAll('#fwMain .fw-row:not(.hd) .n')].map(e => e.textContent), cur: document.querySelector('#sideCur').innerText.replace(/\s+/g, ' '), tree: [...document.querySelectorAll('#sideTree .si .lbl')].map(e => e.textContent), menu: [...document.querySelectorAll('.side .scroll > .si, .side .sfoot > .si')].map(e => e.innerText.trim()), more: [...document.querySelectorAll('#sideMore .more .si')].map(e => e.innerText.trim()), moreOff: getComputedStyle(document.querySelector('#sideMore .more')).display === 'none', setY: document.querySelector('#setOpen').getBoundingClientRect().bottom,
        pv: document.querySelector('#fwPv').innerText.replace(/\s+/g, ' '), go: !!document.querySelector('#fwPv .fp-go[data-go="labform"]'), del: !!document.querySelector('#fwPv [data-cur-del]'), fills: [...document.querySelectorAll('.btn.fill')].filter(e => e.getBoundingClientRect().width > 0).map(e => e.textContent.trim()), title: document.querySelector('#fwTitle').textContent, foot: document.querySelector('#fwFoot').innerText.replace(/\s+/g, ' ') }; });
    ok(s1.order && s1.view === 'list', '② 3분할: 왼쪽 칸 · 파일 목록 · 미리보기 (처음에는 목록 보기)', s1.view);
    ok(s1.rows.includes('2026') && s1.rows.includes('기타') && s1.title === '전체 폴더' && /전체 폴더/.test(s1.foot) && /\d+개 항목/.test(s1.foot), '② 맨 위 폴더 목록 · 제목 · 아래 경로 줄', [s1.rows, s1.title, s1.foot]);
    ok(/측정 목록/.test(s1.cur) && /가람산업\(주\)/.test(s1.cur) && /(?:\d단계|결과)/.test(s1.cur) && /\(주\)가나다 #3/.test(s1.cur) && /LV-26-077/.test(s1.cur) && /D-\d|오늘/.test(s1.cur), '② 왼쪽 칸: 하던 측정(단계) · 발급 전 성적서 기한', s1.cur);
    ok(s1.tree.join() === '전체 폴더', '② 왼쪽 칸: 폴더 나무 없이 「전체 폴더」 하나', s1.tree);
    ok(['QA/QC', '표준물질', '성적서 목록', '허가증', '설정'].every(x => s1.menu.includes(x)) && s1.menu[s1.menu.length - 1] === '설정' && s1.setY < 900 && s1.setY > 780, '② 왼쪽 칸: 바로가기 (QA/QC · 표준물질 · 성적서 목록 · 허가증) · 「설정」은 맨 아래에 늘 보임', [s1.menu, s1.setY]);
    ok(s1.moreOff && ['물질목록', '공정시험기준 개정 이력', '시험기록부 내려받기'].every(x => s1.more.includes(x)), '② 덜 쓰는 메뉴 셋은 「더 보기」 안에 접혀 있음', [s1.moreOff, s1.more]);
    ok(/하던 측정/.test(s1.pv) && /가람산업\(주\)/.test(s1.pv) && /#1/.test(s1.pv) && /#2/.test(s1.pv) && s1.go && s1.del, '② 고른 것이 없으면 미리보기에 하던 측정 · 「이어서 하기」 · 「측정 삭제」', s1.pv);
    ok(s1.fills.join() === '새 측정', '② 채운 단추는 「새 측정」 하나', s1.fills);
    await snap('root');
    // ③ 폴더를 고르면 측정 요약, 두 번 누르면 들어감
    await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; FW.file = null; return fwLoad(); }); await p.waitForFunction(() => FW.path.join() === '2026' && document.querySelectorAll('#fwMain .fw-row.d').length >= 2); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].some(e => /(?:\d단계|결과)/.test(e.textContent)), null, { timeout: 15000 }).catch(() => {});
    const row = n => p.locator('#fwMain .fw-row[data-fw-p]').filter({ hasText: n }).first();
    await row('29. 가람산업(주) #1').click(); await p.waitForTimeout(500);
    const s2 = await p.evaluate(() => ({ path: FW.path.join('/'), dsel: FW.dsel, on: [...document.querySelectorAll('#fwMain .fw-row.on .n')].map(e => e.textContent), st: [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')), pv: document.querySelector('#fwPv').innerText.replace(/\s+/g, ' '), go: document.querySelector('#fwPv .fp-go').textContent, steps: document.querySelectorAll('#fwPv .fp-steps i').length, foot: document.querySelector('#fwFoot').innerText.replace(/\s+/g, ' '), hd: document.querySelector('#fwMain .fw-row.hd').innerText.replace(/\s+/g, ' ') }));
    ok(s2.path === '2026' && s2.dsel === '29. 가람산업(주) #1' && s2.on.join() === s2.dsel, '③ 폴더를 한 번 누르면 고르기만 함 (들어가지 않음)', [s2.path, s2.on]);
    ok(/이름 상태/.test(s2.hd) && /수정한 날/.test(s2.hd) && s2.st.filter(t => /(?:\d단계|결과) /.test(t) && /\d\d\. \d+\. \d+\./.test(t) && /가람산업\(주\) #[12]/.test(t)).length >= 2, '③ 목록: 이름(배출구까지) · 상태(단계) · 수정한 날', [s2.hd, s2.st]);
    ok(/사업장 가람산업\(주\)/.test(s2.pv) && /배출구 #1/.test(s2.pv) && /채취일 (분석 전|\d\d\. \d+\. \d+\.)/.test(s2.pv) && /마지막 저장 \d\d\. \d+\. \d+\. \d\d:\d\d/.test(s2.pv) && /단계 (?:\d단계|결과)/.test(s2.pv) && /MAMO-2026-29/.test(s2.pv) && s2.steps === 0 && s2.go === '이어서 하기', '③ 미리보기: 그 측정의 사업장 · 배출구 · 채취일 · 단계 · 성적서 번호와 「이어서 하기」', s2.pv);
    ok(/중 1개 선택/.test(s2.foot) && /이름 바꾸기/.test(s2.foot) && /삭제/.test(s2.foot), '③ 아래 줄: 고른 개수 · 이름 바꾸기 · 삭제', s2.foot);
    await snap('folder');
    await row('29. 가람산업(주) #1').dblclick(); await p.waitForFunction(() => FW.path.length === 2); await row('시험기록부').dblclick(); await p.waitForFunction(() => FW.path.length === 3 && document.querySelector('#fwMain .fw-row.d'));
    await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].some(e => /값 없음/.test(e.textContent)), null, { timeout: 15000 }).catch(() => {});
    const s3 = await p.evaluate(() => ({ st: [...document.querySelectorAll('#fwMain .fw-row.d')].map(e => e.innerText.replace(/\s+/g, ' ')), back: !document.querySelector('#fwBack').disabled, fwd: document.querySelector('#fwFwd').disabled, title: document.querySelector('#fwTitle').textContent, crumb: document.querySelector('#fwFoot .fw-crumb').innerText.replace(/\s+/g, ' ') }));
    ok(s3.st.filter(t => /^\d+\. .* 값 없음/.test(t)).length === 2 && s3.title === '시험기록부' && /전체 폴더 2026 29\. 가람산업\(주\) #1 시험기록부/.test(s3.crumb), '③ 두 번 누르면 들어감 · 항목 폴더마다 「값 없음」 · 제목과 경로', s3);
    // ④ 뒤로 · 앞으로
    await p.click('#fwBack'); await p.waitForFunction(() => FW.path.length === 2); await p.click('#fwBack'); await p.waitForFunction(() => FW.path.length === 1); await p.click('#fwFwd'); await p.waitForFunction(() => FW.path.length === 2); await p.click('#fwFwd'); await p.waitForFunction(() => FW.path.length === 3 && document.querySelector('#fwFwd').disabled && document.querySelector('#fwTitle').textContent === '시험기록부');
    ok(await p.evaluate(() => FW.path[2] === '시험기록부' && document.querySelector('#fwFwd').disabled), '④ 뒤로 · 앞으로');
    // ⑤ 시험기록부 엑셀을 고르면 그 기록부가 시트 모양 그대로
    await row('01. 먼지').dblclick(); await p.waitForFunction(() => FW.path.length === 4 && document.querySelector('#fwMain .fw-row.xl')); await p.locator('#fwMain .fw-row.xl').first().click();
    await p.waitForSelector('#fwPv .fp-page .sd .sc', { timeout: 120000 }); await p.waitForTimeout(600);
    const s4 = await p.evaluate(() => { const pg = document.querySelector('#fwPv .fp-page').getBoundingClientRect(), box = document.querySelector('#fwPvBox').getBoundingClientRect(), pv = document.querySelector('#fwPv');
      return { wide: pv.classList.contains('wide'), fits: pg.right <= box.right + 1 && pg.width > 200, txt: document.querySelector('#fwPv .fp-page').innerText.replace(/\s+/g, '').slice(0, 400), tabs: [...document.querySelectorAll('#fwPvTabs button')].map(e => e.textContent), btn: [...document.querySelectorAll('#fwPv .fp-b button')].map(e => e.textContent), sub: document.querySelector('#fwPv .fp-t span').textContent, more: [...document.querySelectorAll('#fwPv .fp-more button')].map(e => e.textContent), crumb: document.querySelector('#fwFoot .fw-crumb b').textContent, row: document.querySelector('#fwMain .fw-row.on').innerText.replace(/\s+/g, ' ') }; });
    ok(s4.wide && s4.fits && /시험기록부/.test(s4.txt) && /먼지/.test(s4.txt) && s4.tabs.length >= 2, '⑤ 엑셀: 시트 모양 그대로 · 칸 너비에 맞춤 · 시트 탭', [s4.fits, s4.tabs, s4.txt.slice(0, 60)]);
    ok(s4.btn.join() === '열기,경로 복사,엑셀 받기' && /엑셀 문서/.test(s4.sub) && /값 없음/.test(s4.sub) && /값 없음/.test(s4.row) && s4.more.includes('이 측정 이어서 하기') && /시험기록부\.xlsx$/.test(s4.crumb), '⑤ 「열기」 · 「경로 복사」 · 「엑셀 받기」 · 종류와 상태 · 경로 끝에 파일 이름', s4);
    await snap('file');
    if (s4.tabs.length > 1) { await p.click('#fwPvTabs button:nth-child(2)'); await p.waitForFunction(() => document.querySelector('#fwPvTabs button:nth-child(2)').getAttribute('aria-pressed') === 'true' && document.querySelector('#fwPv .fp-page .sd')); ok(true, '⑤ 시트 탭을 누르면 그 시트'); }
    await p.evaluate(() => { window.__clip = ''; navigator.clipboard.writeText = async t => { window.__clip = t; }; }); await p.click('#fwPv [data-fw-act="path"]'); await p.waitForTimeout(300);
    ok(/LABVAULT\\2026\\29\. 가람산업\(주\) #1\\시험기록부\\01\. 먼지\\.*시험기록부\.xlsx$/.test(await p.evaluate(() => window.__clip)), '⑤ 「경로 복사」: 그 파일의 전체 경로', await p.evaluate(() => window.__clip));
    const dl = p.waitForEvent('download', { timeout: 15000 }).catch(() => null); await p.click('#fwPv [data-fw-act="save"]'); ok(!!(await dl), '⑤ 「엑셀 받기」: 그 파일을 받음');
    // ⑥ 왼쪽 칸 접기 (PC마다 기억) — 접어도 미리보기는 그대로
    await p.click('[data-side-home]'); await p.waitForTimeout(400);
    const s5 = await p.evaluate(() => ({ off: document.body.classList.contains('sideoff'), left: document.querySelector('#fw').getBoundingClientRect().left, side: document.querySelector('.side').getBoundingClientRect().right, ls: localStorage.getItem('lv-side-home'), pv: !!document.querySelector('#fwPv .fp-page .sd') }));
    ok(s5.off && s5.left === 0 && s5.side <= 0 && s5.ls === 'hide' && s5.pv, '⑥ 왼쪽 위 단추로 왼쪽 칸을 접음 · 목록이 넓어짐 · 그려 둔 미리보기는 그대로', s5);
    await snap('nosb');
    await p.evaluate(() => { FW.path = []; }); await p.reload(); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]', { timeout: 60000 });
    ok(await p.evaluate(() => document.body.classList.contains('sideoff') && document.querySelector('#fw').getBoundingClientRect().left === 0), '⑥ 다시 열어도 접힌 채');
    await p.click('[data-side-home]'); await p.waitForTimeout(400);
    ok(await p.evaluate(() => !document.body.classList.contains('sideoff') && localStorage.getItem('lv-side-home') === 'show' && document.querySelector('.side').getBoundingClientRect().left === 0), '⑥ 다시 누르면 펴짐');
    // ⑦ 글 · 그림 · PDF · 그 밖의 파일
    await row('기타').dblclick(); await p.waitForFunction(() => FW.path.join() === '기타' && document.querySelector('#fwMain .fw-row.tx'));
    await row('메모.txt').click(); await p.waitForSelector('#fwPv .fp-txt'); const t1 = await p.evaluate(() => document.querySelector('#fwPv .fp-txt').textContent);
    await row('그림.png').click(); await p.waitForSelector('#fwPv img.fp-img'); await row('허가증.pdf').click(); await p.waitForSelector('#fwPv iframe.fp-pdf');
    const pdf = await p.evaluate(() => ({ src: document.querySelector('#fwPv iframe.fp-pdf').src.slice(0, 5), btn: [...document.querySelectorAll('#fwPv .fp-b button')].map(e => e.textContent) })); await snap('pdf');
    await row('알수없음.bin').click(); await p.waitForSelector('#fwPv .fp-none'); const t2 = await p.evaluate(() => ({ none: document.querySelector('#fwPv .fp-none').innerText, sub: document.querySelector('#fwPv .fp-t span').textContent }));
    ok(/오설록이 남긴 글/.test(t1) && pdf.src === 'blob:' && pdf.btn.join() === '열기,경로 복사,내려받기' && /미리보기가 안 되는 파일/.test(t2.none) && /BIN, 1 B, \d\d\. \d+\. \d+\. \d\d:\d\d/.test(t2.sub), '⑦ 글은 내용 · 그림과 PDF는 보여 줌 · 못 보여 주는 파일은 이름·크기·날짜', [t1, pdf, t2]);
    await p.locator('#fwMain .fw-list').click({ position: { x: 300, y: 500 } }); await p.waitForTimeout(300);
    ok(await p.evaluate(() => !FW.file && !document.querySelector('#fwMain .fw-row.on')), '⑦ 빈 곳을 누르면 고른 것이 풀림');
    // ⑧ 왼쪽 칸에서 사업장을 고르면 그 사업장 측정만 · 찾기
    await p.click('#sideCur [data-fw-site="가람산업(주)"]'); await p.waitForFunction(() => FW.site === '가람산업(주)' && document.querySelectorAll('#fwMain .fw-row.d').length === 2);
    ok(await p.evaluate(() => document.querySelector('#fwTitle').textContent === '2026 가람산업(주)' && [...document.querySelectorAll('#fwMain .fw-row.d .n')].every(e => /가람산업/.test(e.textContent)) && document.querySelector('#sideCur [data-fw-site][aria-current="page"]') !== null), '⑧ 사업장을 고르면 그 사업장의 측정 폴더만 (허가증 폴더는 빠짐)');
    await p.fill('#fwQ', '시험기록부.xlsx'); await p.waitForSelector('#fwMain .fw-row.hit'); ok(await p.locator('#fwMain .fw-row.hit').count() === 3, '⑧ 찾기: 아래 폴더까지', await p.locator('#fwMain .fw-row.hit').count()); await p.locator('#fwMain .fw-row.hit').first().click(); await p.waitForFunction(() => !!FW.file); await p.fill('#fwQ', '없는이름zz'); await p.waitForFunction(() => FW.hits && !FW.hits.length && FW.hq === '없는이름zz' && !fwBusy.n, null, { timeout: 20000 }); await p.waitForTimeout(500); ok(await p.evaluate(() => !FW.file && !/선택/.test(document.querySelector('#fwFoot').innerText)), '⑧ 찾은 것이 없으면 전에 고른 파일도 풀림 (삭제 단추가 남지 않음)', await p.evaluate(() => document.querySelector('#fwFoot').innerText)); await p.fill('#fwQ', ''); await p.waitForFunction(() => !document.querySelector('#fwMain .fw-row.hit'));
    // ⑧ 보기 바꾸기: 칸 보기(누르면 바로 들어감) · 아이콘 보기(한 번 누르면 고름)
    await p.evaluate(() => { FW.path = ['2026']; FW.site = ''; FW.dsel = null; FW.file = null; return fwLoad(); }); await p.waitForFunction(() => !FW.site && document.querySelectorAll('#fwMain .fw-row.d').length === 3);
    await p.click('[data-fw-view="cols"]'); await p.waitForSelector('#fwMain .fw-col'); await p.locator('#fwMain .fw-col').nth(1).locator('[data-fw-p]').filter({ hasText: '29. 가람산업(주) #1' }).click(); await p.waitForFunction(() => FW.path.length === 2 && document.querySelectorAll('#fwMain .fw-col').length === 3);
    const v1 = await p.evaluate(() => ({ pv: /배출구 #1/.test(document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')) && !!document.querySelector('#fwPv .fp-go'), cur: document.querySelectorAll('#fwMain .fw-it.par.cur').length })); await snap('cols');
    await p.click('[data-fw-up="1"]'); await p.waitForFunction(() => FW.path.length === 1); await p.click('[data-fw-view="icons"]'); await p.waitForSelector('#fwMain .fw-grid .fw-it'); await p.locator('#fwMain .fw-grid .fw-it').filter({ hasText: '분석 전 가람산업(주) #2' }).click(); await p.waitForTimeout(400);
    const v2 = await p.evaluate(() => ({ path: FW.path.join('/'), on: [...document.querySelectorAll('#fwMain .fw-it.on')].map(e => e.innerText.trim()), pv: /배출구 #2/.test(document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')) })); await snap('icons');
    ok(v1.pv && v1.cur === 1 && v2.path === '2026' && v2.on.join() === '분석 전 가람산업(주) #2\n결과 없음' && v2.pv, '⑧ 칸 보기 · 아이콘 보기에서도 미리보기에 그 측정 요약', [v1, v2]);
    await p.click('[data-fw-view="list"]'); await p.waitForSelector('#fwMain .fw-row.d'); ok(await p.evaluate(() => JSON.parse(localStorage.getItem('lv-folder-v2')).view === 'list'), '⑧ 보기 방식은 PC마다 기억');
    // ⑨ 좁은 화면: 미리보기가 아래로 · 고른 것이 없으면 접힘
    await p.setViewportSize({ width: 900, height: 800 }); await p.waitForTimeout(400);
    const n0 = await p.evaluate(() => getComputedStyle(document.querySelector('#fwPv')).display);
    await row('29. 가람산업(주) #1').click(); await p.waitForTimeout(400);
    const n1 = await p.evaluate(() => { const m = document.querySelector('#fwMain').getBoundingClientRect(), v = document.querySelector('#fwPv').getBoundingClientRect(); return { below: v.top >= m.bottom - 1 && v.left <= m.left + 1 && v.height > 120, go: !!document.querySelector('#fwPv .fp-go'), over: document.documentElement.scrollWidth <= 900 }; });
    ok(n0 === 'none' && n1.below && n1.go && n1.over, '⑨ 좁은 화면: 고르면 미리보기가 목록 아래에 · 고른 것이 없으면 접힘 · 옆으로 넘치지 않음', [n0, n1]);
    await snap('narrow');
    await p.setViewportSize({ width: 600, height: 800 }); await p.waitForTimeout(400);
    const n2 = await p.evaluate(() => ({ side: document.querySelector('.side').getBoundingClientRect().right, over: document.documentElement.scrollWidth, bar: document.querySelector('#fwBar').getBoundingClientRect().right, nd: document.querySelector('#newDrop').getBoundingClientRect().right }));
    await snap('small'); await p.click('[data-side-home]'); await p.waitForTimeout(400); const n3 = await p.evaluate(() => document.querySelector('.side').getBoundingClientRect().left); await snap('phone');
    ok(n2.side <= 0 && n2.over <= 600 && n2.nd <= 600 && n3 === 0, '⑨ 더 좁으면 왼쪽 칸은 단추로 잠깐 꺼냄 · 단추가 화면 밖으로 나가지 않음', [n2, n3]);
    await p.keyboard.press('Escape'); await p.setViewportSize({ width: 1440, height: 900 }); await p.waitForTimeout(400);
    // ⑩ 「이어서 하기」 · 메뉴
    await p.click('#fwPv .fp-go[data-fw-act="job"]'); await p.waitForFunction(() => location.hash === '#work', null, { timeout: 30000 }); await p.waitForTimeout(1500);
    ok(await p.evaluate(() => document.body.classList.contains('app') && document.querySelector('#fw').hidden && JSON.parse(localStorage.getItem('labform-round-v1')).cur === '#1'), '⑩ 「이어서 하기」: 그 측정(배출구 #1)의 측정 화면으로');
    await p.click('.menuBtn'); await p.waitForTimeout(300); await p.click('.side [data-std-open]'); await p.waitForFunction(() => location.hash === '#std'); ok(true, '⑩ 왼쪽 칸 「표준물질」');
    await p.click('.menuBtn'); await p.waitForTimeout(300); await p.evaluate(() => fwOpen(['기타'])); await p.waitForSelector('#fw:not(.dock):not([hidden]) .fw-row.tx'); await snap('float');
    ok(await p.evaluate(() => { const f = document.querySelector('#fw'), vis = q => { const e = f.querySelector(q); return !!e && e.getBoundingClientRect().width > 0; }; return location.hash === '#std' && FW.path.join() === '기타' && vis('#fwX') && vis('#fwPath') && !vis('#newDrop') && !vis('#fwBack') && vis('#fwFoot [data-fw-do="new"]'); }), '⑩ 다른 화면에서 왼쪽 칸의 폴더를 누르면 뜨는 창으로 (화면은 그대로)');
    await p.click('#fwX'); await p.waitForFunction(() => document.querySelector('#fw').hidden);
    if (await p.evaluate(() => document.body.classList.contains('sideoff'))) await p.click('.menuBtn'); await p.waitForTimeout(300); await p.click('#sideTree [data-fw-go="[]"]'); await p.waitForSelector('#fw.dock:not([hidden]) .fw-row[data-fw-p]');
    ok(await p.evaluate(() => location.hash === '' && FW.path.length === 0 && document.querySelector('#fwTitle').textContent === '전체 폴더'), '⑩ 다른 화면에서 「전체 폴더」를 누르면 첫 화면으로');
    // ⑪ 맨 위 폴더에 허가증을 끌어 놓으면 새 측정 (폴더 안에 놓으면 그 폴더에 넣음)
    await row('기타').dblclick(); await p.waitForFunction(() => FW.path.join() === '기타');
    await p.evaluate(() => { const dt = new DataTransfer(); dt.items.add(new File(['x'], '끌어넣음.txt')); document.querySelector('#fwMain').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row .n')].some(e => e.textContent === '끌어넣음.txt'), null, { timeout: 15000 });
    ok(await p.evaluate(() => location.hash === ''), '⑪ 폴더 안에 놓으면 그 폴더에 들어감');
    await p.evaluate(() => { VS.st = 'none'; FW.err = '연결 전'; fwPaint(); }); await snap('off_cur');   // 연결이 끊긴 채 하던 측정이 있을 때
    ok(await p.evaluate(() => { const v = document.querySelector('#vault'); return !!v && /가람산업\(주\)/.test(v.innerText) && !!v.querySelector('[data-cur-del]') && !!v.querySelector('[data-go="labform"]') && [...document.querySelectorAll('.btn.fill')].filter(e => e.getBoundingClientRect().width > 0).length === 1; }), '⑪ 연결 전에도 하던 측정은 이어서 하거나 삭제할 수 있음 (채운 단추는 여전히 하나)');
    ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  } catch (e) { fail++; console.log('✕ 시험 중 예외 ' + String(e).slice(0, 900)); await snap('err').catch(() => {}); }
  console.log(`home_browser: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})();
