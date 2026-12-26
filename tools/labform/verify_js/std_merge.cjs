// 표준물질: 두 PC가 서로 다른 줄을 고치면 둘 다 남음 (올릴 때 공유 폴더 것을 읽어 이 PC가 고친 칸만 덮어씀) · 한 번 못 올려도 다시 올리고 남의 값도 받음
//   node verify_js/std_merge.cjs <LABVAULT.html>
const L = require('./_std.cjs');
(async () => { const html = process.argv[2]; const srv = await L.serve(html); const url = `http://localhost:${srv.address().port}/`; let pass = 0, fail = 0;
  const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' ' + JSON.stringify(x).slice(0, 600))); };
  const b = await L.chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const errs = [];
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  const { p, f } = await L.openPage(ctx, url, errs, { clear: true });
  const G = await f.evaluate(() => ({ an: STD_G.find(g => g.files.length >= 3).id, hg: STD_G.find(g => /Mercury/.test(g.id)).id, me: STD_G.find(g => /6020A/.test(g.id)).id }));
  // 다른 PC = 공유 폴더의 표준물질.json 을 바로 씀 (lag: 그 PC 시계가 느린 만큼)
  const otherPC = (v, lag = 0) => f.evaluate(async ([v, lag]) => { const h = await LVShare.ready(false); await LVShare.write(h, STD_DIR, STD_FILE, JSON.stringify({ app: '시험기록부', saved: new Date(Date.now() - lag).toISOString(), who: '김하나', v }, null, 1)); }, [v, lag]);
  const server = () => f.evaluate(async () => { const j = await LVShare.readJSON(await LVShare.ready(false), STD_DIR, STD_FILE); return j ? j.v : null; });
  const mine = () => f.evaluate(() => JSON.parse(JSON.stringify(std.v)));
  await f.waitForFunction(() => SHV.st === 'ok', null, { timeout: 60000 });
  // (가) 다른 PC가 올린 값을 받음
  await otherPC({ [G.an]: { lot: 'A-PC-LOT' } }); await f.evaluate(() => stdPull());
  let m = await mine(); ok(m[G.an] && m[G.an].lot === 'A-PC-LOT', '다른 PC가 올린 표준물질을 받음', m);
  // (나) 다른 PC가 또 고침 → 이 PC는 그것을 받기 전에 다른 줄(수은 제조사)을 고침 → 둘 다 남음
  await otherPC({ [G.an]: { lot: 'A-PC-LOT-2' } });
  await L.setStd(p, f, G.hg, 'maker', '견본제조사'); await p.waitForTimeout(4000);
  let s = await server(); m = await mine();
  ok(s && s[G.an] && s[G.an].lot === 'A-PC-LOT-2' && s[G.hg] && s[G.hg].maker === '견본제조사', '공유 폴더: 다른 PC가 고친 lot 과 이 PC가 고친 제조사가 둘 다 남음', s);
  ok(m[G.an] && m[G.an].lot === 'A-PC-LOT-2' && m[G.hg] && m[G.hg].maker === '견본제조사', '이 PC 화면 값도 둘 다', m);
  // (다) 시계가 느린 PC가 올린 값(저장한 때가 이 PC 것보다 옛것)도 받음
  await otherPC(Object.assign({}, s, { [G.an]: { lot: 'SLOW-CLOCK-LOT' } }), 5 * 60 * 1000); await f.evaluate(() => stdPull()); m = await mine();
  ok(m[G.an] && m[G.an].lot === 'SLOW-CLOCK-LOT' && m[G.hg] && m[G.hg].maker === '견본제조사', '시계가 느린 PC가 고친 값도 받음 (저장한 때의 크기를 견주지 않음)', m);
  // (라) 연결이 끊긴 사이 고침 → 화면에 알림 → 프로그램을 닫았다 열어도 못 올린 칸을 기억해 올리고, 그 사이 남이 고친 줄도 받음
  await f.evaluate(() => { window.__rdy = LVShare.ready; LVShare.ready = async () => null; });
  await L.setStd(p, f, G.me, 'lot', 'OFFLINE-LOT'); await p.waitForTimeout(2500);
  const hint = await f.evaluate(() => (document.querySelector('.stdpage .qa-ft .hint') || {}).textContent || '');
  ok(/공유 폴더에는 연결되면 저장됩니다/.test(hint) && await f.evaluate(() => stdDirty), '못 올린 동안 화면에 알려 줌', hint);
  await f.evaluate(() => { LVShare.ready = window.__rdy; });
  s = await server(); ok(s && !s[G.me], '(견줌) 끊긴 동안은 공유 폴더에 없음', s);
  await otherPC(Object.assign({}, s, { [G.an]: { lot: 'A-PC-LOT-3' } }));
  await p.reload(); await p.waitForSelector('#vault', { state: 'attached', timeout: 15000 }).catch(() => {}); if (await p.locator('#vault [data-vault]').count()) await p.click('#vault [data-vault]').catch(() => {});
  await p.waitForTimeout(1500); await p.evaluate(() => { location.hash = '#work'; });
  const f2 = await L.findFrame(p, () => !!(window.__labTest && window.__labTest.setPermit) && typeof stdPull === 'function'); await f2.waitForFunction(() => SHV.st === 'ok', null, { timeout: 60000 });
  const server2 = () => f2.evaluate(async () => { const j = await LVShare.readJSON(await LVShare.ready(false), STD_DIR, STD_FILE); return j ? j.v : null; });
  let s2 = null; for (let i = 0; i < 50; i++) { s2 = await server2(); if (s2 && s2[G.me]) break; await p.waitForTimeout(1000); }
  const m2 = await f2.evaluate(() => ({ v: JSON.parse(JSON.stringify(std.v)), dirty: stdDirty }));
  ok(s2 && s2[G.me] && s2[G.me].lot === 'OFFLINE-LOT' && s2[G.an] && s2[G.an].lot === 'A-PC-LOT-3' && s2[G.hg] && s2[G.hg].maker === '견본제조사', '다시 열어 연결되면 못 올린 값이 올라가고 남의 값은 그대로', s2);
  ok(!m2.dirty && m2.v[G.an] && m2.v[G.an].lot === 'A-PC-LOT-3' && m2.v[G.me] && m2.v[G.me].lot === 'OFFLINE-LOT', '이 PC도 그 사이 남이 고친 값을 받음', m2);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`std_merge: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error('FAIL', String(e && e.stack || e).slice(0, 1500)); process.exit(1); });
