// 첫 화면 자동 새로고침: 탐색기나 다른 PC에서 폴더·파일을 만들고, 바꾸고, 지우면 누르지 않아도 목록과 미리보기가 바뀜 · 프로그램에서 새 폴더·삭제도 바로
// 「폴더 연결」을 누르면 K:\협업 문서함\LABVAULT 경로가 복사됨
//   node verify_js/folder_live.cjs <LABVAULT.html> [화면 앞글자]
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const [html, shot] = process.argv.slice(2); const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(), org = `http://localhost:${srv.address().port}`, ctx = await b.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: shot ? 2 : 1, permissions: ['clipboard-read', 'clipboard-write'] }), p = await ctx.newPage();
  let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  OK  ' : '  ✕ ') + m + (!c && x !== undefined ? ' · ' + JSON.stringify(x).slice(0, 500) : '')); }; const errs = []; p.on('pageerror', e => errs.push(String(e)));
  let say = ''; p.on('dialog', d => d.type() === 'prompt' ? d.accept(say) : d.accept());
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  // 화면을 거치지 않고 폴더를 직접 고침 (탐색기·다른 PC)
  const out = (op, path, text) => p.evaluate(async ([op, path, text]) => { let d = await navigator.storage.getDirectory(); const n = path.at(-1); for (const x of path.slice(0, -1)) d = await d.getDirectoryHandle(x, { create: true });
    if (op === 'dir') await d.getDirectoryHandle(n, { create: true }); else if (op === 'rm') await d.removeEntry(n, { recursive: true }); else { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write(text); await w.close(); } }, [op, path, text]);
  const row = n => p.locator('#fwMain .fw-row, #fwMain .fw-it').filter({ hasText: n }), see = async (n, on = true) => { try { await row(n).first().waitFor({ state: on ? 'visible' : 'detached', timeout: 9000 }); return true; } catch (e) { return false; } };
  try {
    await p.goto(org); await p.waitForSelector('#vault'); await p.waitForTimeout(500); if (shot) await p.screenshot({ path: shot + 'off.png' });
    await p.click('#vault [data-vault]'); await p.waitForFunction(() => !document.querySelector('#vault'), null, { timeout: 30000 });
    ok(await p.evaluate(() => navigator.clipboard.readText()) === 'K:\\협업 문서함\\LABVAULT', '① 「폴더 연결」을 누르면 경로가 복사됨');
    await p.waitForTimeout(1500);
    await out('dir', ['공용 자료']); ok(await see('공용 자료'), '② 밖에서 만든 폴더가 저절로 보임');
    await row('공용 자료').first().dblclick(); await p.waitForTimeout(1200);
    await out('file', ['공용 자료', '메모.txt'], '처음'); ok(await see('메모.txt'), '③ 밖에서 넣은 파일이 저절로 보임');
    await row('메모.txt').first().click(); await p.waitForFunction(() => /처음/.test((document.querySelector('#fwPvBox') || {}).textContent || ''), null, { timeout: 8000 });
    await out('file', ['공용 자료', '메모.txt'], '고친 내용'); ok(await p.waitForFunction(() => /고친 내용/.test((document.querySelector('#fwPvBox') || {}).textContent || ''), null, { timeout: 9000 }).then(() => true, () => false), '④ 보던 파일을 밖에서 고치면 미리보기도 바뀜');
    await out('rm', ['공용 자료', '메모.txt']); ok(await see('메모.txt', false) && !await p.locator('#fwPvBox').count(), '⑤ 밖에서 지운 파일이 목록과 미리보기에서 사라짐');
    say = '새로 만든 폴더'; await p.click('[data-fw-do="new"]'); ok(await see('새로 만든 폴더'), '⑥ 프로그램에서 만든 새 폴더가 바로 보임');
    await row('새로 만든 폴더').first().click(); await p.locator('#fwFoot [data-fw-do="del"]').click(); ok(await see('새로 만든 폴더', false), '⑦ 프로그램에서 삭제하면 바로 사라짐');
    await p.setInputFiles('#fwAddFile', { name: '넣은것.txt', mimeType: 'text/plain', buffer: Buffer.from('a') }); ok(await see('넣은것.txt'), '⑧ 「파일 넣기」로 넣으면 바로 보임');
    // 바뀐 것이 없으면 다시 그리지 않음 (고른 줄·스크롤이 그대로)
    await p.waitForTimeout(4000); await p.evaluate(() => { document.querySelector('#fwMain').firstElementChild.__same = 1; }); await p.waitForTimeout(7000); ok(await p.evaluate(() => !!document.querySelector('#fwMain').firstElementChild.__same), '⑨ 바뀐 것이 없으면 화면을 건드리지 않음');
    await out('rm', ['공용 자료']); ok(await p.waitForFunction(() => document.querySelector('#fwTitle').textContent === '전체 폴더', null, { timeout: 9000 }).then(() => true, () => false), '⑩ 보던 폴더가 지워지면 위 폴더로');
    ok(!errs.length, '화면 오류 없음', errs);
  } catch (e) { fail++; console.log('  ✕ 예외 ' + String(e).slice(0, 500)); if (shot) await p.screenshot({ path: shot + 'err.png' }); }
  console.log(`folder_live: ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})();
