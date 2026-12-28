// 표준물질: 고치면 지금 연 측정의 모든 배출구(보고 있지 않은 배출구 포함) 공유 폴더 엑셀이 새 값으로 다시 써짐
//   · 발급완료한 배출구는 그때 쓴 표준물질 그대로 · 표준물질이 바뀐 뒤 측정을 열면 값 하나 고치지 않아도 다시 써짐 · 표준물질 화면에서 「측정」으로 가면 측정 화면
//   node verify_js/std_all.cjs <LABVAULT.html>
const L = require('./_std.cjs');
(async () => { const html = process.argv[2]; const srv = await L.serve(html); const url = `http://localhost:${srv.address().port}/`; let pass = 0, fail = 0;
  const ok = (c, m, x) => { c ? pass++ : fail++; console.log((c ? '  ✓ ' : '  ✕ ') + m + (c || x === undefined ? '' : ' ' + JSON.stringify(x).slice(0, 600))); };
  const b = await L.chromium.launch(); const ctx = await b.newContext({ viewport: { width: 1440, height: 900 } }); const errs = [];
  await ctx.addInitScript(() => { window.__lvTestDir = async () => navigator.storage.getDirectory(); window.__LABFORM_TEST = true; });
  const { p, f } = await L.openPage(ctx, url, errs, { clear: true });
  const st = await L.makeRound(p, f); ok(st['#1'] && st['#1'][0] > 0 && st['#2'] && st['#2'][0] === st['#2'][1], '배출구 둘의 기록부가 공유 폴더에 만들어짐', st);
  const gid = await f.evaluate(() => STD_G.find(g => g.files.length >= 3).id);
  const lots = () => f.evaluate(async gid => { const o = {}; for (const c of RD.stacks) { o[c] = []; for (const x of STD_G.find(g => g.id === gid).files) { const fb = await __folderBytes(c, x); o[c].push(fb ? (await __stdCells(fb.bytes, x, gid))[0].lot : null); } } return o; }, gid);
  const until = async (fn, sec) => { let v; for (let i = 0; i < sec; i++) { v = await lots(); if (fn(v)) break; await p.waitForTimeout(1000); } return v; };
  const all = (v, c, lot) => !!v && !!v[c] && v[c].length >= 3 && v[c].every(x => x === lot);
  const base = await lots(), old = base['#1'][0];
  // (1) 고침 → 두 배출구 모두
  await L.setStd(p, f, gid, 'lot', 'NEW-LOT-77'); await p.evaluate(() => { location.hash = '#work'; }); await p.waitForTimeout(800);
  const fr = await f.evaluate(() => ({ hash: location.hash, std: !!document.querySelector('.stdpage'), board: !!document.querySelector('[data-rd-o], #round') }));
  ok(fr.hash === '' && !fr.std && fr.board, '표준물질을 고친 뒤 「측정」으로 가면 측정 화면이 나옴', fr);
  let v = await until(v => all(v, '#1', 'NEW-LOT-77') && all(v, '#2', 'NEW-LOT-77'), 60);
  ok(all(v, '#1', 'NEW-LOT-77'), '지금 배출구(#1) 파일에 새 lot', v['#1']); ok(all(v, '#2', 'NEW-LOT-77'), '보고 있지 않은 배출구(#2) 파일에도 새 lot', v['#2']);
  { let c = '', seen = []; for (let i = 0; i < 40; i++) { c = await f.evaluate(() => RD.cur + (SHV.busy || SHV.pending ? ' 쓰는 중' : '')); if (seen[seen.length - 1] !== c) seen.push(c); if (c === '#1') break; await p.waitForTimeout(250); } ok(c === '#1', '다시 쓰기가 끝나면 지금 배출구는 그대로 #1', seen); if (seen.length > 1) console.log('    (지나온 값: ' + seen.join(', ') + ')'); }
  // (2) #2 의 성적서를 발급완료로 해 두면 #2 는 그대로 두고 #1 만
  let R = null; for (const x of p.frames()) if (await x.evaluate(() => typeof window.__lvIssued === 'function' && typeof window.__lvPutReport === 'function').catch(() => false)) R = x;
  ok(!!R, '성적서가 같이 떠 있음'); const rid = await f.evaluate(() => RD.id);
  const putRep = issued => R.evaluate(r => window.__lvPutReport({ report: r }), { id: 'std-all-2', issueNo: 'LV-26-902', stackName: '가람산업(주) #2', stackCode: '#2', labRound: rid, client: '견본기관', issued, pages: [{ id: 'p1', sampleDate: '2026-11-20' }], items: [], updatedAt: new Date().toISOString() });
  await putRep(true); await p.waitForTimeout(800);
  const iss = await f.evaluate(() => { rdIssued.c = {}; return [rdIssued('#1'), rdIssued('#2')]; }); ok(iss[0] === false && iss[1] === true, '시험기록부가 #2 만 발급완료로 앎', iss);
  await L.setStd(p, f, gid, 'lot', 'LOT-AFTER-ISSUE'); await p.evaluate(() => { location.hash = '#work'; });
  v = await until(v => all(v, '#1', 'LOT-AFTER-ISSUE'), 40); await p.waitForTimeout(12000); v = await lots();
  ok(all(v, '#1', 'LOT-AFTER-ISSUE'), '발급 전 배출구(#1)는 새 lot', v['#1']); ok(all(v, '#2', 'NEW-LOT-77'), '발급완료한 배출구(#2)는 그때 쓴 lot 그대로', v['#2']);
  const fz = await f.evaluate(async gid => { const g = STD_G.find(g => g.id === gid), x = g.files[0]; await rdUse('#2'); const w = stdWrites(x), fb = await readBook(await buildFile(x)), u = g.use.find(u => u.f === x); const lot = fb.sheets[u.sheet].get(u.c.lot); await rdUse('#1'); return { w: JSON.stringify(w), lot: lot && lot.v }; }, gid);
  ok(/NEW-LOT-77/.test(fz.w) && fz.lot === 'NEW-LOT-77', '발급완료한 배출구는 화면이 만드는 엑셀도 그때 표준물질', fz);
  // (3) 측정을 닫은 사이 표준물질이 바뀜 → 다시 열면 값 하나 고치지 않아도 두 배출구 모두 새 값
  await putRep(false); await p.waitForTimeout(800); await f.evaluate(() => { rdIssued.c = {}; });   // 발급완료를 취소
  const path = await f.evaluate(() => SHV.path.slice()); await p.waitForTimeout(1500);
  await f.evaluate(() => window.__lvDropRound()); await p.waitForTimeout(800);
  await L.setStd(p, f, gid, 'lot', 'LOT-WHILE-CLOSED'); await p.evaluate(() => { location.hash = '#work'; }); await p.waitForTimeout(3000);
  ok(await f.evaluate(() => !RD), '측정을 닫음');
  await f.evaluate(async path => { await shOpenPath(path); }, path); await p.waitForTimeout(1000);
  ok(await f.evaluate(() => !!RD && RD.stacks.length === 2), '측정을 다시 엶 (배출구 둘)');
  v = await until(v => all(v, '#1', 'LOT-WHILE-CLOSED') && all(v, '#2', 'LOT-WHILE-CLOSED'), 60);
  ok(all(v, '#1', 'LOT-WHILE-CLOSED') && all(v, '#2', 'LOT-WHILE-CLOSED'), '다시 연 측정: 값 하나 고치지 않아도 두 배출구 파일이 새 표준물질로', v);
  ok(old && old !== 'NEW-LOT-77', '(견줌) 처음 lot 은 양식 값', old);
  ok(!errs.length, '화면 오류 없음', errs.slice(0, 3));
  console.log(`std_all: 시험 통과 ${pass}/${pass + fail}`); await b.close(); srv.close(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error('FAIL', String(e && e.stack || e).slice(0, 1500)); process.exit(1); });
