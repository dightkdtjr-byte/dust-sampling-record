// 표준물질: 설정에서 고치면 그것을 쓰는 모든 기록부 엑셀에 들어가고 서버(_공통\표준물질.json)로 공유
//   node verify_js/std.cjs <LABVAULT.html> [스크린샷]
const { chromium } = require('playwright'); const fs = require('fs'); const http = require('http');
(async () => { const html = process.argv[2], shot = process.argv[3]; let pass = 0, fail = 0; const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' ' + JSON.stringify(x))); };
  const srv = http.createServer((q, r) => { r.writeHead(200, { 'content-type': 'text/html; charset=utf-8' }); fs.createReadStream(html).pipe(r); }).listen(0);
  const b = await chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: shot ? 2 : 1 }); const errs = [];
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); });
  const open = async () => { const p = await ctx.newPage(); p.on('pageerror', e => errs.push(String(e))); p.on('dialog', d => d.accept('시험자')); await p.goto(`http://localhost:${srv.address().port}/`); await p.waitForSelector('#vault', { state: 'attached' }); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {}); return p; };
  const p = await open();
  await p.evaluate(() => { location.hash = '#set'; }); await p.waitForSelector('#lv [data-std-open]'); await p.click('#lv [data-std-open]');   // 설정 화면의 단추 (왼쪽 칸에도 같은 바로가기가 있음)
  const fr = () => p.frames().find(f => f !== p.mainFrame() && f.url() !== 'about:blank' && f.name() !== 'x') ;
  let F = null; for (let i = 0; i < 120 && !F; i++) { for (const f of p.frames()) { try { if (await f.evaluate(() => typeof STD_G !== 'undefined' && !!document.querySelector('.stdpage'))) { F = f; break; } } catch (e) {} } if (!F) await p.waitForTimeout(500); }
  ok(!!F, '설정 「표준물질 · 고치기」 → 표준물질 화면'); if (!F) throw new Error('표준물질 화면 없음');
  const n = await F.evaluate(() => STD_G.length); ok(n >= 6, '양식에서 읽은 표준물질 줄', n);
  const gi = await F.evaluate(() => STD_G.findIndex(g => g.files.length >= 3));   // 음이온 혼합 표준 (브로민·염화수소·플루오린)
  await F.fill(`input[data-std="${gi}"][data-k="lot"]`, 'NEW-LOT-77'); await F.dispatchEvent(`input[data-std="${gi}"][data-k="lot"]`, 'change');
  await F.fill(`input[data-std="${gi}"][data-k="exp"]`, '2028-03-15'); await F.dispatchEvent(`input[data-std="${gi}"][data-k="exp"]`, 'change');
  if (shot) { await p.waitForTimeout(600); await p.screenshot({ path: shot }); }
  const x = await F.evaluate(async (gi) => { const g = STD_G[gi], out = [];
    for (const f of g.files) { const z = await JSZip.loadAsync(await buildFile(f)); const u = g.use.find(u => u.f === f), sp = await sheetPath(z, u.sheet), xml = await z.file(sp).async('string'), ss = await z.file('xl/sharedStrings.xml').async('string');
      const cell = ref => (xml.match(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`)) || [''])[0]; out.push({ f, lot: cell(u.c.lot), exp: cell(u.c.exp), hasLot: /NEW-LOT-77/.test(cell(u.c.lot)) || /NEW-LOT-77/.test(ss) }); }
    const other = FILE_LIST.find(f => !g.files.includes(f) && STD[f]); return { out, w: stdWrites(g.files[0]), wo: stdWrites(other).length, day: xlDay('2028-03-15') }; }, gi);
  ok(x.out.length >= 3 && x.out.every(o => o.hasLot), '고친 lot NO. 가 그 표준물질을 쓰는 모든 기록부 엑셀에 들어감', x.out.map(o => [o.f, o.lot.slice(0, 90)]));
  ok(x.out.every(o => new RegExp(`<v>${x.day}</v>`).test(o.exp) && !/t="(s|str|inlineStr)"/.test(o.exp)), '파기일은 날짜 값으로 (서식 그대로)', x.out.map(o => o.exp.slice(0, 90)));
  ok(x.wo === 0, '안 고친 표준물질의 기록부는 양식 값 그대로');
  let sv = null; for (let i = 0; i < 40 && !sv; i++) { sv = await p.evaluate(async () => { try { const r = await navigator.storage.getDirectory(); const d = await (await r.getDirectoryHandle('_공통')).getFileHandle('표준물질.json'); return JSON.parse(await (await d.getFile()).text()); } catch (e) { return null; } }); if (!sv) await p.waitForTimeout(500); }
  ok(sv && Object.values(sv.v || {}).some(v => v.lot === 'NEW-LOT-77' && v.exp === '2028-03-15'), '서버 _공통\\표준물질.json 에 저장', sv);
  // 다른 PC: 이 PC 저장소를 비우고 다시 열면 서버 값을 받음
  const got = await F.evaluate(async () => { std = cleanStd(null); stdDirty = false; stdSave(); await stdPull(); return Object.values(std.v).some(v => v.lot === 'NEW-LOT-77' && v.exp === '2028-03-15') && stdWrites(STD_G.find(g => g.files.length >= 3).files[0]).length === 2; });
  ok(got, '이 PC에 값이 없어도(다른 PC) 서버의 표준물질 값을 받음');
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`std: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 800)); process.exit(1); });
