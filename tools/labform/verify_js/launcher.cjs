// 실행 파일(LABVAULT 실행.bat → labvault_server.ps1) 시험: 폴더를 고르지 않아도 서버에 연결됨
//   node verify_js/launcher.cjs <LABVAULT.html> <labvault_server.ps1> <pwsh 실행 파일> <임시 폴더>
const { chromium } = require('playwright'); const fs = require('fs'); const path = require('path'); const { spawn } = require('child_process');
const [html, ps1, pwsh, tmp] = process.argv.slice(2);
if (!tmp) { console.error('쓰는 법: node verify_js/launcher.cjs <LABVAULT.html> <labvault_server.ps1> <pwsh> <임시 폴더>'); process.exit(2); }
let pass = 0, fail = 0; const ok = (c, m, d) => { if (c) pass++; else { fail++; console.log('  ✕', m, d !== undefined ? String(JSON.stringify(d)).slice(0, 400) : ''); } };
(async () => {
  fs.rmSync(tmp, { recursive: true, force: true }); const app = path.join(tmp, 'app'), root = path.join(tmp, 'LABVAULT'); fs.mkdirSync(app, { recursive: true });
  fs.mkdirSync(path.join(root, '2026', '허가증', '견본산업(주)'), { recursive: true }); fs.writeFileSync(path.join(root, '2026', '허가증', '견본산업(주)', '허가증.pdf'), '%PDF-1.4 test');
  fs.copyFileSync(html, path.join(app, 'LABVAULT.html')); fs.copyFileSync(ps1, path.join(app, 'labvault_server.ps1'));
  const uf = path.join(tmp, 'url.txt');
  const sv = spawn(pwsh, ['-NoLogo', '-NoProfile', '-File', path.join(app, 'labvault_server.ps1'), '-Root', root, '-NoBrowser'], { env: Object.assign({}, process.env, { LV_URL_FILE: uf, LV_AUTO_PAIR: '1', LV_OPEN_LOG: path.join(tmp, 'open.log') }), stdio: 'ignore' });
  let url = ''; for (let i = 0; i < 100 && !url; i++) { await new Promise(r => setTimeout(r, 200)); try { url = fs.readFileSync(uf, 'utf8').trim(); } catch (e) {} }
  ok(/^http:\/\/localhost:\d+\/\?k=[0-9a-f]{64}$/.test(url), '도우미가 뜸 (이 PC 안에서만 듣는 주소 + 열쇠)', url.replace(/k=.*/, 'k=…'));
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1360, height: 860 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  try {
    const base = url.replace(/\?.*/, '');
    const r0 = await ctx.request.get(base + '__lv/list?p=', { failOnStatusCode: false }); ok(r0.status() === 403, '열쇠 없이는 폴더를 못 봄', r0.status());
    { const K = { 'X-LV-Key': url.split('k=')[1] }; fs.writeFileSync(path.join(root, '열기.hwp'), 'x'); fs.writeFileSync(path.join(root, '위험.bat'), 'x');
      const a = await ctx.request.post(base + '__lv/open?p=' + encodeURIComponent('열기.hwp'), { headers: K, failOnStatusCode: false }), bb = await ctx.request.post(base + '__lv/open?p=' + encodeURIComponent('위험.bat'), { headers: K, failOnStatusCode: false });
      let lg = ''; try { lg = fs.readFileSync(path.join(tmp, 'open.log'), 'utf8'); } catch (e) {}
      ok(a.status() === 200 && /열기\.hwp/.test(lg) && bb.status() === 403 && !/위험/.test(lg), '두 번 눌러 열기: 어떤 파일이든 이 PC 기본 프로그램으로 (실행 파일은 거절)', [a.status(), bb.status(), lg]);
      fs.rmSync(path.join(root, '열기.hwp')); fs.rmSync(path.join(root, '위험.bat')); }
    const r1 = await ctx.request.get(base + '__lv/list?p=' + encodeURIComponent('../'), { headers: { 'X-LV-Key': url.split('k=')[1] }, failOnStatusCode: false }); ok(r1.status() === 400, '서버 폴더 밖으로는 못 나감', r1.status());
    await p.goto(url); await p.waitForSelector('.site', { timeout: 60000 });
    const st = await p.evaluate(() => ({ vault: !!document.querySelector('#vault'), line: document.querySelector('.srvline[data-vault]').innerText, sites: [...document.querySelectorAll('.site')].map(e => e.innerText.replace(/\s+/g, ' ')), url: location.search }));
    ok(!st.vault && st.line === '서버 연결됨' && st.sites.some(t => /견본산업\(주\)/.test(t)) && st.url === '', '열자마자 연결됨 (폴더 선택·단추 누름 없음) · 사업장이 보임 · 주소에서 열쇠 지움', st);
    await p.click('.side [data-side-more]'); await p.click('#newSite'); await p.waitForFunction(() => /#site=/.test(location.hash));
    ok(fs.readdirSync(root).some(y => fs.existsSync(path.join(root, y, '허가증', '시험자'))), '「+ 새 사업장」 → 실제 폴더가 생김');
    await p.evaluate(() => { location.hash = ''; }); await p.waitForSelector('#newDrop');
    await p.waitForSelector('#fw.dock:not([hidden]) .fw-it');   // 첫 화면 = 큰 파인더
    await p.click('[data-fw-view="icons"]'); await p.dblclick('#fw .fw-grid .fw-it:has-text("2026")'); await p.waitForFunction(() => /2026/.test(document.querySelector('#fwPath').innerText));
    await p.evaluate(() => { const dt = new DataTransfer(); dt.items.add(new File(['abc123'], 'memo_test.txt')); document.querySelector('#fwBody').dispatchEvent(new DragEvent('drop', { dataTransfer: dt, bubbles: true, cancelable: true })); });
    let w = ''; for (let i = 0; i < 40 && !w; i++) { await p.waitForTimeout(250); try { w = fs.readFileSync(path.join(root, '2026', 'memo_test.txt'), 'utf8'); } catch (e) {} }
    ok(w === 'abc123', '폴더 창에 끌어 놓기 → 실제 폴더에 파일', w);
    await p.reload(); await p.waitForSelector('.site', { timeout: 60000 });
    ok(!(await p.$('#vault')), '새로 고쳐도 그대로 연결');
    // LABVAULT.html 을 그냥 연 경우 (file://): 켜지면 이 PC의 도우미를 찾아 바로 연결 (폴더 선택 없음). 시험에서는 윈도 확인 창을 자동 「예」
    const c2 = await b.newContext({ viewport: { width: 1360, height: 860 } }); const q = await c2.newPage(); q.on('pageerror', e => errs.push(String(e))); q.on('dialog', d => d.accept('시험자'));
    let picker = 0; await c2.addInitScript(() => { window.showDirectoryPicker = async () => { window.__picked = (window.__picked || 0) + 1; throw Object.assign(new Error('x'), { name: 'AbortError' }); }; });
    await q.goto(require('url').pathToFileURL(path.resolve(html)).href); await q.waitForSelector('.site', { timeout: 60000 }).catch(() => {});
    const s2 = await q.evaluate(() => ({ vault: !!document.querySelector('#vault'), line: document.querySelector('.srvline[data-vault]').innerText, sites: [...document.querySelectorAll('.site b')].map(e => e.textContent), picked: window.__picked || 0, proto: location.protocol }));
    ok(s2.proto === 'file:' && !s2.vault && s2.line === '서버 연결됨' && s2.sites.includes('견본산업(주)') && s2.picked === 0, '파일로 그냥 열어도 켜지면 바로 연결 (폴더 선택 창 안 뜸)', s2);
    await q.reload(); await q.waitForSelector('.site', { timeout: 60000 }).catch(() => {});
    ok(!(await q.$('#vault')) && (await q.evaluate(() => window.__picked || 0)) === 0, '다시 열어도 바로 연결');
    const r2 = await ctx.request.get(base + '__lv/list?p=', { headers: { Origin: 'https://example.com', 'X-LV-Key': url.split('k=')[1] }, failOnStatusCode: false }); ok(r2.status() === 403, '웹사이트에서 오는 요청은 거절', r2.status());
    await c2.close();
    ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  } finally { await b.close(); sv.kill(); }
  console.log(`launcher: 시험 통과 ${pass}/${pass + fail}`); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 700)); process.exit(1); });
