// 폴더에 넣은 엑셀 자동 읽기 · 채취기록부 실측산소 · 허가증 대조 먼저 (v3.0)
//   node verify_js/folder_read.cjs <시험기록부.html>
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => {
  const html = process.argv[2];
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1900, height: 900 } }); const p = await ctx.newPage();
  const errs = []; p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept(d.type() === 'prompt' ? '시험자' : undefined));
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  let pass = 0, fail = 0; const ok = (c, l, d) => { c ? pass++ : fail++; if (!c) console.log('  ✕ ' + l + (d === undefined ? '' : ' · ' + JSON.stringify(d).slice(0, 600))); };
  await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForFunction(() => !!window.LVShare && !!document.querySelector('#btnShare') && window.__labTest && window.__labTest.setPermit, null, { timeout: 120000 });
  await p.evaluate(async () => { const root = await navigator.storage.getDirectory(); for await (const [n] of root.entries()) await root.removeEntry(n, { recursive: true }); });
  await p.click('#btnShare'); await p.waitForSelector('#shConnect'); await p.click('#shConnect'); await p.waitForFunction(() => document.querySelector('#btnShare').dataset.st === 'ok');
  await p.evaluate(() => closeModal());
  const P = { id: 'x', site: '가람산업(주)', permitNo: '1', periods: [], stacks: [{ code: '#1', items: [{ name: '먼지', unit: 'mg/Sm³', limits: ['10(12)'], masterId: 'dust' }, { name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }, { code: '#2', items: [{ name: '황화수소', unit: 'ppm', limits: ['5'], masterId: 'h2s' }] }] };
  await p.waitForTimeout(1500); await p.evaluate(P => { closeModal(); window.__labTest.setPermit(P); }, P); await p.waitForTimeout(300); await p.evaluate(() => closeModal());
  ok(await p.locator('.pmc').count() === 1 && await p.locator('.rv-list').count() === 0, '배출구를 고르기 전에는 허가증 대조 화면이 먼저');
  await p.click('.pmc-pick[data-rd-stack="#1"]'); await p.waitForTimeout(400); await p.click('#rdStepNext'); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]'); await p.waitForTimeout(400);
  const q = frag => p.locator('[data-rd-o="#1"] .rv-r', { hasText: frag }).locator('input[data-rd-q]');
  const row = async frag => (await p.locator('[data-rd-o="#1"] .rv-r', { hasText: frag }).innerText()).replace(/\s+/g, ' ');
  // 채취기록부 실측산소
  await p.evaluate(() => { ensureJob(); entry.job.files.push({ name: '채취기록부.xlsx', fmt: 'x', kind: '', hash: 'h1', at: new Date().toISOString(), o2: 11.5 }); saveEntry(); render(); });
  await q('먼지').first().fill('4.2'); await q('먼지').first().press('Tab'); await p.waitForTimeout(800); let t = await row('먼지');
  ok(!/실측산소 입력/.test(t) && /4\.0/.test(t) && await q('먼지').nth(1).inputValue() === '11.5', '시료채취기록부의 실측산소가 자동으로 들어가 보정됨', t);
  await q('먼지').nth(1).fill('10'); await q('먼지').nth(1).press('Tab'); await p.waitForTimeout(800); t = await row('먼지');
  ok(await q('먼지').nth(1).inputValue() === '10' && !/4\.0/.test(t), '실측산소를 직접 넣으면 그 값으로', t);
  // 폴더에 넣은 시험기록부
  const made = await p.evaluate(async () => {
    const f = FILE_LIST.find(x => /황화수소/.test(x)), keep = JSON.stringify(entry.wb[f] || null); let i = 0;
    for (const u of unitsOf(f)) { if (u.fld.g === 'name' || u.fld.pol !== 'sample') continue; entSet(f, u.c, String(Number((1.5 + (i++ % 40) * 0.37).toFixed(2)))); }
    const bytes = await buildFile(f); if (keep === 'null') delete entry.wb[f]; else entry.wb[f] = JSON.parse(keep); saveEntry(); for (const k in CALC) delete CALC[k]; render();
    const h = await LVShare.getDir(), path = LVShare.jobPath(isoDate(info.sample), info.site, info.stack, '시험기록부', rdRoundDate());
    await LVShare.write(h, path, '사람이 넣은 황화수소.xlsx', bytes); return { f, path, n: i, deep: isDeep(f) };
  });
  ok(made.n > 0 && !made.deep, '시험 준비: 채운 황화수소 기록부를 폴더에 넣음', made);
  await p.evaluate(() => document.activeElement && document.activeElement.blur()); await p.waitForFunction(() => !SHV.busy && !SHV.pending, null, { timeout: 120000 });
  let n1 = await p.evaluate(() => window.__labTest.folderScan()); await p.waitForTimeout(600);
  for (let i = 0; i < 60 && !(await p.evaluate(f => !!(entry.wb[f] || {}).src, made.f)); i++) { n1 += await p.evaluate(() => window.__labTest.folderScan()); await p.waitForTimeout(500); }   // 자동 읽기가 먼저 돌고 있으면 그쪽이 읽음
  const st = await p.evaluate(f => ({ deep: isDeep(f), src: (entry.wb[f] || {}).src, cur: RD.cur, vals: Object.keys((entry.wb[f] || {}).vals || {}).length }), made.f);
  ok(n1 <= 1 && st.deep && st.src && /사람이 넣은/.test(st.src.name) && st.vals >= made.n && st.cur === '#1', '폴더에 넣은 시험기록부를 자동으로 읽음', { n1, st });
  t = await row('황화수소'); ok(/사람이 넣은/.test(t), '줄에 읽은 파일 이름이 보임', t);
  await p.waitForFunction(() => SHV.at && !SHV.busy && !SHV.pending, null, { timeout: 240000 });
  const n2 = await p.evaluate(() => window.__labTest.folderScan()), n3 = await p.evaluate(() => window.__labTest.folderScan());
  ok(n2 === 0 && n3 === 0, '프로그램이 쓴 파일 · 이미 읽은 파일은 다시 읽지 않음', [n2, n3]);
  const n4 = await p.evaluate(async made => { const h = await LVShare.getDir(); await LVShare.write(h, made.path, '메모.xlsx', new Uint8Array([1, 2, 3])); return window.__labTest.folderScan(); }, made);
  ok(n4 === 0 && !(await p.locator('#modal.open').count()), '양식이 아닌 파일은 조용히 넘어감', n4);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`folder_read: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 900)); process.exit(1); });
