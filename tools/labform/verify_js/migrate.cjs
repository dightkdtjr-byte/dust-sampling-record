// 예전 폴더 모양(사업장\회차\종류\배출구 · 허가증\연도\사업장)이 새 모양으로 옮겨지는지
//   node verify_js/migrate.cjs <LABVAULT.html>
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => { const html = process.argv[2]; let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' ' + JSON.stringify(x))); };
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const p = await ctx.newPage(); const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자'));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault');
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true });
    const put = async (parts, name, data) => { let d = root; for (const x of parts) d = await d.getDirectoryHandle(x, { create: true }); const w = await (await d.getFileHandle(name, { create: true })).createWritable(); await w.write(data); await w.close(); };
    await put(['가람산업(주)', '2026-11-20 회차', '시험기록부', '#1'], '먼지 시험기록부.xlsx', 'AAA'); await put(['가람산업(주)', '2026-11-20 회차', '채취기록부', '#1'], '채취기록부.xlsx', 'BBBB');
    await put(['가람산업(주)', '2026-11-20 회차', '시험기록부', '#2'], '먼지 시험기록부.xlsx', 'CC'); await put(['가람산업(주)', '허가증'], '허가증.pdf', '%PDF-old'); await put(['가람산업(주)'], '메모.txt', 'memo');
    await put(['허가증', '2026', '견본산업(주)'], '허가증.pdf', '%PDF-2'); await put(['내 자료'], '그냥.txt', 'x'); });
  await p.reload(); await p.waitForSelector('#vault'); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {});
  const tree = async () => p.evaluate(async () => { const out = {}; const walk = async (d, path) => { for await (const [n, h] of d.entries()) { if (h.kind === 'directory') await walk(h, [...path, n]); else out[[...path, n].join('/')] = (await h.getFile()).size; } }; await walk(await navigator.storage.getDirectory(), []); return out; });
  let t = {}; for (let i = 0; i < 60; i++) { const x = await tree().catch(e => { if (!/NotFoundError/.test(String(e))) throw e; return null; }); if (!x) { await p.waitForTimeout(300); continue; } t = x;   /* 훑는 사이에 프로그램이 파일을 옮기면 다시 */ if (!Object.keys(t).some(k => k.startsWith('가람산업(주)/')) && Object.keys(t).some(k => /^2026\/채취 [\d. ]+가람산업\(주\) #2\//.test(k))) break; await p.waitForTimeout(500); }
  const K = Object.keys(t);
  ok(K.some(k => /^2026\/채취 [\d. ]+가람산업\(주\) #1\/시험기록부\/먼지 시험기록부\.xlsx$/.test(k) && t[k] === 3) && K.some(k => /^2026\/채취 [\d. ]+가람산업\(주\) #1\/채취기록부\/채취기록부\.xlsx$/.test(k) && t[k] === 4) && K.some(k => /^2026\/채취 [\d. ]+가람산업\(주\) #2\/시험기록부\/먼지 시험기록부\.xlsx$/.test(k)), '예전 사업장\\회차\\종류\\배출구 → 연도\\「채취일 사업장 배출구」\\종류', K.filter(k => /^2026/.test(k)));
  ok(K.some(k => /^\d{4}\/허가증\/가람산업\(주\)\/허가증\.pdf$/.test(k)) && t['2026/허가증/견본산업(주)/허가증.pdf'] === 6, '허가증 → 연도\\허가증\\사업장 (사업장 안 것 · 허가증\\연도 것 모두)', K.filter(k => /허가증/.test(k)));
  ok(t['기타/가람산업(주)/메모.txt'] === 4, '사업장 폴더에 있던 다른 파일 → 기타\\사업장', K.filter(k => /메모/.test(k)));
  ok(!K.some(k => k.startsWith('가람산업(주)/') || k.startsWith('허가증/')), '옮긴 예전 폴더는 맨 위에서 없어짐', K.filter(k => /^(가람|허가증)/.test(k)));
  ok(t['_프로그램용/예전 폴더/가람산업(주)/2026-11-20 회차/시험기록부/#1/먼지 시험기록부.xlsx'] === 3 && t['_프로그램용/예전 폴더/가람산업(주)/메모.txt'] === 4, '원래 폴더는 _프로그램용\\예전 폴더 에 그대로 보관');
  ok(t['내 자료/그냥.txt'] === 1, '측정 폴더가 아닌 폴더는 건드리지 않음');
  await p.evaluate(() => { location.hash = ''; }); await p.waitForFunction(() => [...document.querySelectorAll('#sideTree .site')].some(e => /가람산업/.test(e.innerText)), null, { timeout: 30000 }).catch(() => {});
  ok(await p.evaluate(() => [...document.querySelectorAll('#sideTree .site')].some(e => /가람산업/.test(e.innerText))), '옮긴 뒤 왼쪽 칸 폴더 나무(연도 › 사업장)에 그대로 보임');
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`migrate: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
