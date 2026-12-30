// 폴더 창에서 직접: 삭제 · 이름 바꾸기 · 새 폴더 (아래 단추 · 오른쪽 단추 메뉴 · Delete)
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const html = process.argv[2], out = process.argv[3];
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage();
  let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else { fail++; console.log('  ✕ ' + m + (x !== undefined ? ' · ' + JSON.stringify(x) : '')); } };
  const errs = []; p.on('pageerror', e => errs.push(String(e))); let say = '새이름', asked = []; p.on('dialog', d => { asked.push(d.type() + ':' + d.message().slice(0, 30)); d.accept(d.type() === 'prompt' ? say : undefined); });
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault', { state: 'attached' });
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.reload(); await p.waitForSelector('#vault', { state: 'attached' }); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); await p.waitForTimeout(2500);
  await p.evaluate(async () => { const r = await navigator.storage.getDirectory(), g = await r.getDirectoryHandle('기타', { create: true });
    const put = async (d, n) => { const w = await (await d.getFileHandle(n, { create: true })).createWritable(); await w.write('x'); await w.close(); };
    await put(g, '지울파일.txt'); await put(g, '남길파일.txt'); const d = await g.getDirectoryHandle('옛이름', { create: true }); await put(d, '안.txt'); await g.getDirectoryHandle('지울폴더', { create: true }); });
  await p.evaluate(() => { location.hash = '#home'; }); await p.waitForTimeout(1500);
  const ls = () => p.evaluate(async () => { const r = await navigator.storage.getDirectory(), g = await r.getDirectoryHandle('기타'); const o = []; for await (const [n] of g.entries()) o.push(n); return o.sort(); });
  const item = n => p.locator('#fw [data-fw-p]').filter({ hasText: n }).first();
  await item('기타').dblclick(); await p.waitForTimeout(800);   // 목록 보기: 두 번 누르면 들어감
  await item('지울파일.txt').click(); await p.waitForTimeout(400);
  ok(await p.locator('#fwBar [data-fw-do="new"]').count() === 1 && await p.locator('#fwFoot [data-fw-do="rename"]').count() === 1 && await p.locator('#fwFoot [data-fw-do="del"]').count() === 1, '위 막대에 새 폴더 · 고르면 아래 줄에 이름 바꾸기 · 삭제 단추'); await p.click('#fwFoot [data-fw-do="del"]'); await p.waitForTimeout(1200);
  let l = await ls(); ok(!l.includes('지울파일.txt') && l.includes('남길파일.txt') && asked.some(a => /^confirm/.test(a)), '파일 삭제: 물어본 뒤 서버에서 지움', { l, asked });
  await item('옛이름').click({ button: 'right' }); await p.waitForTimeout(300);
  { const mt = await p.locator('#fwMenu').innerText().catch(() => ''); ok(['열기', '복사', '잘라내기', '이름 바꾸기', '삭제', '새 폴더'].every(x => mt.split(/\n/).includes(x)), '오른쪽 단추 메뉴: 열기, 복사, 잘라내기, 이름 바꾸기, 삭제, 새 폴더', mt); }
  if (out) await p.screenshot({ path: out + '_menu.png' });
  await p.click('#fwMenu [data-m="rename"]'); await p.waitForTimeout(1500);
  l = await ls(); const inner = await p.evaluate(async () => { try { const r = await navigator.storage.getDirectory(); await (await (await r.getDirectoryHandle('기타')).getDirectoryHandle('새이름')).getFileHandle('안.txt'); return true; } catch (e) { return false; } });
  ok(l.includes('새이름') && !l.includes('옛이름') && inner, '폴더 이름 바꾸기: 안의 파일도 그대로', l);
  await item('지울폴더').click({ button: 'right' }); await p.click('#fwMenu [data-m="del"]'); await p.waitForTimeout(1200);
  l = await ls(); ok(!l.includes('지울폴더'), '폴더 삭제', l);
  say = '만든폴더'; await p.click('#fwBar [data-fw-do="new"]'); await p.waitForTimeout(1200);
  l = await ls(); ok(l.includes('만든폴더'), '새 폴더', l);
  await item('남길파일.txt').click(); await p.waitForTimeout(300); await p.keyboard.press('Delete'); await p.waitForTimeout(1200);
  l = await ls(); ok(!l.includes('남길파일.txt'), 'Delete 키로 삭제', l);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  if (out) await p.screenshot({ path: out + '_fw.png' });
  console.log(`fw_ops: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
