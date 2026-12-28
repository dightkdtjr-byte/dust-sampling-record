// 홈 파일 브라우저: 같은 이름 파일 고르기 · 두 번 누름 · 프로그램이 쓰는 폴더 지킴 · 같은 이름 파일 넣기 (이름은 모두 지어낸 것)
//   node verify_js/fw_pick.cjs work/LABVAULT.html <빈 임시 폴더>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const start = require('./_lvsrv.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 500))); };
(async () => {
  const [html, tmp] = process.argv.slice(2); const root = path.join(tmp, 'LABVAULT'); fs.rmSync(root, { recursive: true, force: true });
  const put = (rel, txt) => { const f = path.join(root, ...rel); fs.mkdirSync(path.dirname(f), { recursive: true }); fs.writeFileSync(f, txt); };
  const M1 = '01. 가람산업(주) #1', M2 = '02. (주)가나다 #2';
  for (const [m, site, st, t] of [[M1, '가람산업(주)', '#1', 'A-ONE'], [M2, '(주)가나다', '#2', 'B-TWO-LONGER']]) { for (const k of ['채취기록부', '성적서']) fs.mkdirSync(path.join(root, '2026', m, k), { recursive: true });
    put(['2026', m, '시험기록부', '측정정보.txt'], t); put(['2026', m, '_프로그램용', '폴더.json'], JSON.stringify({ site, round: '2026-11-20 회차', stack: st, no: +m.slice(0, 2) })); }
  put(['읽어보기.txt'], 'x'); put(['2026', '메모.txt'], 'YEAR-LEVEL'); put(['2026', M1, '메모.txt'], 'MEASURE-LEVEL-1'); put(['2026', M1, '시험기록부', '결과.xlsx'], 'OLD-CONTENT'); put(['2026', M1, '시험기록부', '자료.csv'], 'a,b');
  put(['2026', '허가증', '가람산업(주)', '허가증.pdf'], 'pdf'); put(['2026', M1, '참고', '원본.xlsx'], 'SRC');
  const S = start(html, root); const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  const errs = [], dl = []; let say = '시험자', yes = true; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => { dl.push(d.type() + ':' + d.message().slice(0, 80)); if (d.type() === 'prompt') d.accept(say); else yes ? d.accept() : d.dismiss(); });
  await ctx.addInitScript(() => { window.__opens = []; window.open = function (u) { window.__opens.push(String(u)); return null; }; HTMLAnchorElement.prototype.click = function () { window.__opens.push('a:' + this.href.slice(0, 40)); }; });
  const item = n => p.locator('#fw [data-fw-p]').filter({ hasText: n }).first();
  const col = (i, n) => p.locator('#fw .fw-col').nth(i).locator(`[data-fw-p][title="${n}"]`);
  const fileText = () => p.evaluate(async () => FW.file ? { path: FW.path.join('/'), name: FW.file.name, size: FW.file.size, text: await (await FW.file.handle.getFile()).text() } : null);
  const toasts = () => p.evaluate(() => window.__toasts.slice());
  const dir1 = path.join(root, '2026', M1), kd = path.join(dir1, '시험기록부');
  try {
    await p.goto(S.url); await p.waitForSelector('#fw.dock:not([hidden]) [data-fw-p]', { timeout: 120000 });
    await p.evaluate(() => { window.__toasts = []; const o = window.toast; window.toast = function (m) { window.__toasts.push(String(m)); return o.apply(this, arguments); }; });
    // ① 찾기에서 같은 이름 파일 가운데 둘째 측정 것을 고름
    await p.fill('#fwQ', '측정정보'); await p.waitForSelector('#fw .fw-row.hit');
    const hits = await p.evaluate(() => [...document.querySelectorAll('#fw .fw-row.hit')].map(e => JSON.parse(e.dataset.fwP).join('/')));
    await p.locator('#fw .fw-row.hit').nth(hits.findIndex(h => /가나다/.test(h))).click(); await p.waitForTimeout(1200);
    let f = await fileText(); ok(hits.length === 2 && f && f.text === 'B-TWO-LONGER' && /가나다/.test(f.path), '① 찾기: 누른 측정의 측정정보.txt 가 잡힘', f);
    // ② 칸 보기: 위 폴더에 같은 이름 파일이 있어도 누른 폴더의 것
    await p.fill('#fwQ', ''); await p.click('[data-fw-view="cols"]'); await p.click('[data-fw-up="0"]'); await p.waitForTimeout(600);
    await col(0, '2026').click(); await p.waitForTimeout(600); await col(1, M1).click(); await p.waitForTimeout(800);
    await col(2, '메모.txt').click(); await p.waitForTimeout(600);
    f = await fileText(); ok(f && f.text === 'MEASURE-LEVEL-1', '② 칸 보기: 누른 폴더의 메모.txt 가 잡힘', f);
    await col(1, '메모.txt').click(); await p.waitForTimeout(600);
    f = await fileText(); ok(f && f.text === 'YEAR-LEVEL', '② 위 폴더의 메모.txt 를 누르면 그쪽 것', f);
    // ③ 두 번 누름 = 열기 (칸·목록·아이콘 보기)
    await col(1, M1).click(); await p.waitForTimeout(600); await col(2, '시험기록부').click(); await p.waitForTimeout(800);
    for (const v of ['cols', 'list', 'icons']) { await p.click(`[data-fw-view="${v}"]`); await p.waitForTimeout(700); S.log.length = 0; await item('자료.csv').dblclick(); await p.waitForTimeout(900);
      const o = S.log.filter(l => /^OPEN /.test(l)); ok(o.length === 1 && /자료\.csv$/.test(o[0]), `③ ${v} 보기: 파일을 두 번 누르면 한 번 엶`, o); }
    await p.click('[data-fw-view="cols"]'); await p.waitForTimeout(700);
    // ④ 같은 이름 파일을 끌어 넣음
    const drop = list => p.evaluate(names => { const dt = new DataTransfer(); for (const [n, t] of names) dt.items.add(new File([t], n)); document.querySelector('#fwBody').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); }, list);
    const till = async f => { for (let i = 0; i < 60 && !f(); i++) await p.waitForTimeout(200); await p.waitForTimeout(700); };   // 다른 검사와 같이 돌면 늦어짐
    let d0 = dl.length; yes = false; await drop([['결과.xlsx', 'NEW-CONTENT']]); await till(() => dl.length > d0);
    ok(fs.readFileSync(path.join(kd, '결과.xlsx'), 'utf8') === 'OLD-CONTENT' && dl.length === d0 + 1 && /이미 있습니다/.test(dl[d0]), '④ 같은 이름: 묻고, 「취소」면 그대로 둠', dl.slice(d0));
    d0 = dl.length; yes = true; await drop([['결과.xlsx', 'NEW-CONTENT'], ['자료.csv', 'c,d'], ['새파일.txt', 'N']]); await till(() => fs.existsSync(path.join(kd, '새파일.txt')));
    ok(fs.readFileSync(path.join(kd, '결과.xlsx'), 'utf8') === 'NEW-CONTENT' && fs.existsSync(path.join(kd, '새파일.txt')) && dl.length === d0 + 1, '④ 여러 개가 겹쳐도 한 번만 묻고, 「확인」이면 바꿔 넣음', dl.slice(d0));
    d0 = dl.length; await drop([['처음.txt', 'F']]); await till(() => fs.existsSync(path.join(kd, '처음.txt')));
    ok(fs.existsSync(path.join(kd, '처음.txt')) && dl.length === d0, '④ 새 이름은 묻지 않고 넣음', dl.slice(d0));
    // ⑤ 프로그램이 쓰는 폴더는 이름 바꾸기·삭제를 막음
    const menu = async (loc, m) => { await loc.click({ button: 'right' }); await p.click(`#fwMenu [data-m="${m}"]`); await p.waitForTimeout(1500); };
    d0 = dl.length; say = '시험기록부 옛것'; const lock = async loc => { await loc.click({ button: 'right' }); await p.waitForTimeout(300); const n = await p.locator('#fwMenu [data-m="rename"], #fwMenu [data-m="del"]').count(); await p.keyboard.press('Escape'); await p.waitForTimeout(300); return n === 0; };
    ok(await lock(col(2, '시험기록부')), '⑤ 「시험기록부」 폴더 메뉴에 이름 바꾸기·삭제가 없음'); await p.evaluate(t => fwDo('rename', t), { path: ['2026', M1], name: '시험기록부', kind: 'directory' }); await p.waitForTimeout(800);
    ok(fs.existsSync(kd) && !fs.existsSync(path.join(dir1, say)) && dl.length === d0, '⑤ 「시험기록부」 폴더 이름 바꾸기 막음 (묻는 창 없음)', [fs.readdirSync(dir1), dl.slice(d0)]);
    await p.evaluate(t => fwDo('del', t), { path: ['2026', M1], name: '_프로그램용', kind: 'directory' }); await p.waitForTimeout(800);   // 목록에는 안 보이는 폴더
    ok(fs.existsSync(path.join(dir1, '_프로그램용', '폴더.json')) && dl.length === d0, '⑤ 「_프로그램용」 폴더 삭제 막음', dl.slice(d0));
    ok(await lock(col(1, '허가증')), '⑤ 연도 안 「허가증」 폴더 메뉴에도 없음'); await p.evaluate(t => fwDo('del', t), { path: ['2026'], name: '허가증', kind: 'directory' }); await p.waitForTimeout(800);
    ok(fs.existsSync(path.join(root, '2026', '허가증', '가람산업(주)', '허가증.pdf')) && dl.length === d0, '⑤ 연도 안 「허가증」 폴더 삭제 막음', dl.slice(d0));
    say = '01. 가람산업(주) 바꿈'; await menu(col(1, M1), 'rename');
    ok(fs.existsSync(dir1) && dl.length === d0 && await p.locator('#fwPv [data-no-in]').isVisible(), '⑤ 측정 폴더 이름 바꾸기 = 성적서 번호 칸이 열림 (폴더는 그대로)', [fs.readdirSync(path.join(root, '2026')), dl.slice(d0), (await toasts()).slice(-1)]);
    ok((await toasts()).filter(t => /이름을 바꿀 수 없습니다|바꾸거나 삭제할 수 없습니다/.test(t)).length === 3, '⑤ 막을 때마다 까닭을 알림', (await toasts()).slice(-5));
    // ⑥ 보통 폴더·파일은 그대로 됨 · 확장자를 빼먹으면 붙여 줌
    await p.keyboard.press('Escape'); await col(1, M1).click(); await p.waitForTimeout(1000);
    await col(2, '참고').click(); await p.waitForTimeout(800); say = '확장자없음'; await menu(col(3, '원본.xlsx'), 'rename');
    ok(fs.existsSync(path.join(dir1, '참고', '확장자없음.xlsx')) && !fs.existsSync(path.join(dir1, '참고', '원본.xlsx')), '⑥ 파일 이름 바꾸기: 확장자를 붙여 줌', fs.readdirSync(path.join(dir1, '참고')));
    say = '참고 자료'; await menu(col(2, '참고'), 'rename');
    ok(fs.existsSync(path.join(dir1, '참고 자료', '확장자없음.xlsx')) && !fs.existsSync(path.join(dir1, '참고')), '⑥ 보통 폴더 이름 바꾸기는 그대로 됨', fs.readdirSync(dir1));
    ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  } catch (e) { fail++; console.log('✕ 시험 중 예외 ' + String(e).slice(0, 700)); }
  console.log(`fw_pick: 시험 통과 ${pass}/${pass + fail}`); await b.close(); S.close(); process.exit(fail ? 1 : 0);
})();
