// 첫 화면: 측정 폴더가 바로 보이는 파일 브라우저 · 놓은 파일을 알아보고 맞는 측정에 넣음 (시료채취기록부·시험기록부, 사업장·배출구·채취일)
//   node verify_js/auto_take.cjs <LABVAULT.html> [화면 저장할 폴더/앞글자]      견본 엑셀은 여기서 지어내어 만듦 (python3 + openpyxl)
const { chromium } = require('playwright'); const fs = require('fs'), http = require('http'), SP = require('./_sp_make.cjs');
(async () => {
  const [html, shot] = process.argv.slice(2); const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(), ctx = await b.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: shot ? 2 : 1 }), p = await ctx.newPage(), errs = [], says = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => { if (d.type() !== 'prompt') says.push(d.message()); d.accept('시험자'); });
  let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + m + (x === undefined ? '' : ' · ' + JSON.stringify(x).slice(0, 700))); }, snap = async n => { if (shot) await p.screenshot({ path: `${shot}${n}.png` }); };
  try {
    await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
    await p.goto(`http://localhost:${srv.address().port}/`); await p.click('#vault [data-vault]'); await p.waitForFunction(() => VS.st === 'ok'); await p.evaluate(() => { location.hash = '#work'; });
    let f = null; for (let i = 0; i < 160 && !f; i++) { for (const x of p.frames()) if (x !== p.mainFrame() && await x.evaluate(() => !!(window.__labTest && window.__labTest.setPermit)).catch(() => false)) f = x; if (!f) await p.waitForTimeout(300); }
    const it = (name, unit, l, masterId) => ({ name, unit, limits: [l], masterId });
    await f.evaluate(P => window.__labTest.setPermit(P), { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [it('황화수소', 'ppm', '5', 'h2s')] }, { code: '#2', items: [it('암모니아', 'ppm', '20', 'nh3')] }] }); await p.waitForTimeout(400);
    for (const s of ['#1', '#2']) { await f.click(`.pmc-pick[data-rd-stack="${s}"]`); await p.waitForTimeout(250); } await f.click('#rdStepNext'); await p.waitForTimeout(400); await f.click('#rdInfoSave'); await f.waitForSelector('.rv-spd', { timeout: 60000 });
    await f.waitForFunction(() => !SHV.busy && !SHV.pending && RD.stacks.every(c => (c === RD.cur ? SHV : RD.jobs[c].sh || {}).path), null, { timeout: 90000 }); await p.waitForTimeout(1500);
    const day = await f.evaluate(() => isoDate(info.sample)), b64 = SP.make(day);
    // 채운 황화수소 시험기록부 (프로그램에서 받아 채운 것과 같은 파일)
    const form = await SP.form(f, '#1', '황화수소'); await SP.blank(f);
    await f.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 90000 });
    const home = async () => { await p.evaluate(() => { location.hash = ''; }); await p.waitForFunction(() => where().v === 'home' && document.querySelectorAll('#fwMain .fw-row[data-fw-p]').length > 2, null, { timeout: 30000 }); await p.waitForTimeout(900); };
    const drop = (q, list) => p.evaluate(([q, list]) => { const dt = new DataTransfer(); for (const [n, b] of list) dt.items.add(new File([Uint8Array.from(atob(b), c => c.charCodeAt(0))], n)); document.querySelector(q).dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, [q, list]);
    const files = (stack, kind) => p.evaluate(async ([st, k]) => { const m = FW.ms.find(i => i.stack === st), h = LVShare.raw(await LVShare.ready(false)); return (await LVShare.list(h, [m.y, m.dir, k])).filter(x => x.kind === 'file').map(x => x.name); }, [stack, kind]);
    // ① 맨 위에 측정 폴더가 바로 보임 · 최근 번호부터 · 폴더도 그대로
    await home(); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row.d .t')].some(e => /단계|결과/.test(e.textContent)), null, { timeout: 20000 });
    const rows = () => p.evaluate(() => [...document.querySelectorAll('#fwMain .fw-row:not(.hd) .n')].map(e => e.textContent)), r0 = await rows(), gh = await p.evaluate(() => [...document.querySelectorAll('#fwMain .fw-gh')].map(e => e.textContent)); await snap('home');
    ok(/#2$/.test(r0[0]) && /#1$/.test(r0[1]) && r0.includes(day.slice(0, 4)) && gh.length === 2 && new RegExp('^' + day.slice(0, 4) + '년 측정').test(gh[0]), '① 측정 폴더가 바로 보이고(최근 번호부터) 아래에 연도·기타 폴더', [r0, gh]);
    // ② 측정을 누르면 그 자리에서 펼쳐짐 · 다른 측정을 누르면 앞엣것은 접힘 · 「파일 넣기」
    const row = n => p.locator('#fwMain .fw-row[data-fw-p]').filter({ has: p.locator('.n', { hasText: n }) }).first(); await row('#1').click(); await p.waitForFunction(() => document.querySelectorAll('#fwMain .fw-put').length === 2); const r1 = await rows(), s1 = await p.evaluate(() => ({ path: FW.path.length, pv: /배출구 #1/.test(document.querySelector('#fwPv').innerText.replace(/\s+/g, ' ')) })); await snap('open');
    ok(r1.slice(2, 5).join() === '채취기록부,시험기록부,성적서' && s1.path === 0 && s1.pv, '② 측정을 누르면 채취기록부·시험기록부·성적서가 펼쳐지고 오른쪽에 요약', [r1, s1]);
    await row('시험기록부').locator('.fw-x').click(); await p.waitForFunction(() => [...document.querySelectorAll('#fwMain .fw-row .n')].some(e => /^01\. 황화수소/.test(e.textContent))); await row('01. 황화수소').locator('.fw-x').click(); await p.waitForSelector('#fwMain .fw-row.xl'); await p.locator('#fwMain .fw-row.xl').first().click(); await p.waitForSelector('#fwPv .pv-t', { timeout: 60000 });
    ok(await p.evaluate(() => FW.path.length === 0 && FW.at.length === 4 && document.querySelectorAll('#fwMain .fw-row.on').length === 1), '② 펼친 채로 안쪽 엑셀까지 가서 미리보기'); await snap('deep');
    await row('#2').click(); await p.waitForTimeout(600); const r2 = await rows(); ok(r2[1] === '채취기록부' && r2.filter(x => x === '채취기록부').length === 1, '② 다른 측정을 누르면 그 측정만 펼쳐짐', r2);
    // ③ 아무 데나 놓은 시료채취기록부: 사업장·배출구·날짜로 #2 를 찾아 넣고 읽음
    await drop('#fwBody', [['아무이름.xlsx', b64('a.xlsx')]]); 
    await f.waitForFunction(() => (withJob('#2', () => ((entry.job || {}).files || []).map(x => x.name).join())) === '아무이름.xlsx', null, { timeout: 60000 }).catch(() => {});
    const a = await f.evaluate(() => ({ two: withJob('#2', () => ((entry.job || {}).files || []).map(x => x.name)), one: withJob('#1', () => ((entry.job || {}).files || []).map(x => x.name)), modal: document.querySelector('#modal').classList.contains('open') })); ok(a.two.join() === '아무이름.xlsx' && !a.one.length && !a.modal && !(await p.locator('#fwAsk').count()), '③ 시료채취기록부: 묻지 않고 #2 에 들어가 읽힘', a);
    ok((await files('#2', '채취기록부')).includes('아무이름.xlsx'), '③ 원본은 #2 의 채취기록부 폴더에');
    // ④ 시험기록부: 놓은 곳과 상관없이 시험기록부로 알아봄 (채취기록부 줄 위에 놓아도)
    await f.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 90000 }); await home(); await drop('#fwMain', [['값 채운 것.xlsx', form]]); 
    await f.waitForFunction(() => withJob('#1', () => { const x = FILE_LIST.find(x => /황화수소/.test(x)); return ((entry.wb[x] || {}).src || {}).name === '값 채운 것.xlsx'; }), null, { timeout: 60000 }).catch(() => {});
    const w1 = await f.evaluate(() => withJob('#1', () => { const x = FILE_LIST.find(x => /황화수소/.test(x)), w = entry.wb[x] || {}; return { src: (w.src || {}).name, n: Object.keys(w.vals || {}).length }; })); const asked = await p.locator('#fwAsk').count(), in01 = await p.evaluate(async () => { const m = FW.ms.find(i => i.stack === '#1'), h = LVShare.raw(await LVShare.ready(false)); return (await LVShare.list(h, [m.y, m.dir, '시험기록부', '01. 황화수소'])).map(x => x.name); }); ok(!asked && w1.src === '값 채운 것.xlsx' && w1.n > 5 && in01.includes('값 채운 것.xlsx') && !(await files('#1', '시험기록부')).some(n => /xlsx$/.test(n)) && await p.evaluate(() => where().v === 'home') && !(await files('#1', '채취기록부')).includes('값 채운 것.xlsx'), '④ 시험기록부: #1 의 「01. 황화수소」 폴더에 들어가 값이 읽힘 (첫 화면 그대로)', [asked, w1, in01, await files('#1', '시험기록부'), await files('#1', '채취기록부'), await p.evaluate(() => where())]);
    // ⑤ 측정을 못 정한 파일·다른 엑셀만 물음
    await f.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 90000 }); await home(); await drop('#fwBody', [['다른곳.xlsx', b64('b.xlsx')], ['회의.xlsx', b64('memo.xlsx')]]); await p.waitForSelector('#fwAsk[open]', { timeout: 60000 }); await snap('ask');
    const q = await p.evaluate(() => ({ t: document.querySelector('#fwAsk').innerText.replace(/\s+/g, ' '), v: document.querySelector('#fwAsk select').value, dis: document.querySelector('#fwAsk [data-ok]').disabled, n: document.querySelectorAll('#fwAsk select').length })); ok(/견본산업\(주\) #7/.test(q.t) && /시험기록부가 아님/.test(q.t) && q.n === 1 && q.v === '' && q.dis, '⑤ 맞는 측정이 없으면 고르게 함 (저절로 넣지 않음)', q);
    await p.click('#fwAsk [data-x]'); await p.waitForTimeout(400); ok(!(await files('#1', '채취기록부')).includes('다른곳.xlsx') && !(await files('#2', '채취기록부')).includes('다른곳.xlsx') && await p.evaluate(() => location.hash === ''), '⑤ 취소하면 아무것도 넣지 않음');
    // ⑥ #2 줄에 #1 파일을 놓으면 그냥 넣지 않고 물음
    const at2 = await p.evaluate(() => { const e = [...document.querySelectorAll('#fwMain .fw-row.d')].find(e => /#2$/.test(e.querySelector('.n').textContent)); e.id = 'at2'; return !!e; }); await drop('#at2', [['일번것.xlsx', b64('c.xlsx')]]); await p.waitForSelector('#fwAsk[open]', { timeout: 60000 }).catch(() => {}); ok(at2 && await p.locator('#fwAsk').count() === 1, '⑥ 놓은 측정과 파일의 배출구가 다르면 물음'); await p.click('#fwAsk [data-x]').catch(() => {});
    // ⑦ 허가증은 새 측정, 좁은 화면
    await p.setViewportSize({ width: 1180, height: 800 }); await p.waitForTimeout(400); ok(await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth && document.querySelector('#newDrop').getBoundingClientRect().right <= innerWidth), '⑦ 좁은 화면에서도 단추가 넘치지 않음'); await snap('narrow');
    ok(!errs.length, '화면 오류 없음', errs.slice(0, 3)); if (says.length) console.log('  물음: ' + says.map(s => s.slice(0, 60)).join(' | '));
  } catch (e) { fail++; console.log('  ✕ 멈춤: ' + String(e).slice(0, 600)); await snap('err'); }
  console.log(`auto_take: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})();
