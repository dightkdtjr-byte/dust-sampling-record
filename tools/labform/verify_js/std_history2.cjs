// 표준물질 연혁 (2): 건수가 한도를 넘으면 오래된 것부터 묶음 파일로 (지워지지 않음 · 다른 PC가 되살려 넣지 않음 · 연혁 화면에는 모두 보임)
//   · 발급완료한 배출구는 그때 표준물질 그대로이고 화면에 「발급 때 표준물질 (날짜)」가 조용히 보임 (최신과 같거나 발급 전이면 안 보임)
//   node verify_js/std_history2.cjs <빈 임시 폴더> [화면 파일 앞글자]
const { chromium, fs, path, startServer, sleep, T, boot, waitFor, make, PM, F1, logJ, shown, edit, rowOf, sync, local, openLog } = require('./_stdh.cjs');
(async () => { const ok = T('std_history2'); const S = startServer(process.argv[2]); const b = await chromium.launch(); const shot = process.argv[3];
  const P1 = await boot(b, S, 'PC1'), P2 = await boot(b, S, 'PC2'); const Y = new Date().toISOString().slice(0, 4), oldFile = path.join(S.root, '_공통', `표준물질연혁_묶음_${Y}.json`);
  const oldJ = () => { try { return JSON.parse(fs.readFileSync(oldFile, 'utf8')); } catch (e) { return null; } };
  // (1) 묶음: PC1 의 한도를 4건(넘으면 2건만 남김)으로 낮추고 서로 다른 줄 6곳을 고침
  await P1.F.evaluate(() => { STDLOG_MAX = 4; STDLOG_KEEP = 2; });
  for (let q = 0; q < 3; q++) { await edit(P1, q, 'maker', '견본제조' + q); await sleep(2500); }
  await sync(P1); await sync(P2); ok((await local(P2)).log.length === 3 && !oldJ(), '한도 안: 세 건 모두 한 파일에 있고 PC2 도 세 건을 앎', [(await local(P2)).log.length, !!oldJ()]);
  for (let q = 3; q < 6; q++) { await edit(P1, q, 'maker', '견본제조' + q); await sleep(2500); }
  await sync(P1); const m = logJ(S), o = oldJ(), mi = shown(m).map(e => e.id), oi = ((o && o.log) || []).map(e => e.id);
  ok(!!o && oi.length >= 2 && mi.length <= 4, '한도를 넘으면 오래된 것이 묶음 파일로 감', { main: mi.length, old: oi.length });
  ok(new Set([...mi, ...oi]).size === 6 && mi.length + oi.length === 6, '여섯 건이 하나도 빠지지 않고 겹치지도 않음', [mi.length, oi.length]);
  ok(m.before && shown(m).every(e => e.at >= m.before) && o.log.every(e => e.at < m.before), '묶음에는 오래된 것, 본 파일에는 그 뒤의 것', m.before);
  await sync(P2); await sync(P2); const m2 = logJ(S), l2 = await local(P2);
  ok(shown(m2).length === mi.length && l2.before === m.before && l2.log.length === mi.length, '옛 건을 알고 있던 PC2 가 맞춰도 묶음으로 간 것을 본 파일에 되살리지 않음', [shown(m2).length, l2.log.length, l2.before]);
  const rows = await openLog(P2); await sleep(2500); const n2 = await P2.F.evaluate(() => document.querySelectorAll('.stdlog tbody tr').length);
  ok(n2 === 6, 'PC2 연혁 화면에는 묶음으로 간 것까지 여섯 건 모두 보임', [rows.length, n2]);
  await P1.F.evaluate(() => { STDLOG_MAX = 1000; STDLOG_KEEP = 600; });
  // (2) 발급완료한 배출구: 그때 표준물질 그대로 + 화면 표시
  console.log('  만든 수', await make(P1, PM('가람산업(주)'))); await sleep(20000);
  let R = null; for (let q = 0; q < 60 && !R; q++) { for (const x of P1.p.frames()) if (await x.evaluate(() => typeof window.__lvIssuedAt === 'function' && typeof window.__lvPutReport === 'function').catch(() => false)) R = x; if (!R) await sleep(1000); }
  ok(!!R, '성적서가 같이 떠 있음'); const rid = await P1.F.evaluate(() => RD.id);
  const putRep = issued => R.evaluate(r => window.__lvPutReport({ report: r }), { id: 'std-h-2', issueNo: 'LV-26-903', stackName: '가람산업(주) #2', stackCode: '#2', labRound: rid, client: '견본기관', issued, issuedAt: issued ? '2026-12-20' : '', pages: [{ id: 'p1', sampleDate: '2026-11-20' }], items: [], updatedAt: new Date().toISOString() });
  await putRep(true); await sleep(1000);
  const fz = () => P1.F.evaluate(() => { rdIssued.c = {}; return [rdIssued('#1'), rdIssued('#2'), stdFrozen('#1'), stdFrozen('#2')]; });
  let z = await fz(); ok(z[0] === false && z[1] === true && z[2] === null && z[3] === null, '발급완료했어도 표준물질이 최신과 같으면 표시 없음', z);
  const i = await rowOf(P1); await edit(P1, i, 'lot', 'LOT-AFTER'); await sleep(1000);
  z = await fz(); ok(z[2] === null && z[3] === '26. 12. 20.', '표준물질을 고치면 발급완료한 #2 만 「발급 때 표준물질」 (발급일)', z);
  const w = await P1.F.evaluate(f => { const g = STD_G.find(g => g.use.some(u => u.f === f)), lotOf = c => withJob(c, () => (stdWrites(f).find(x => x[1] === g.use.find(u => u.f === f).c.lot) || [])[2] || g.d.lot); return [lotOf('#1'), lotOf('#2'), g.d.lot]; }, F1);
  ok(w[0] === 'LOT-AFTER' && w[1] === w[2], '진행 중인 #1 은 최신 값, 발급완료한 #2 는 그때 값', w);
  await P1.p.evaluate(() => { location.hash = '#work'; }); await sleep(800); await P1.F.evaluate(() => { location.hash = ''; if (typeof rdStep !== 'undefined' && rdStep !== 'in') { rdStep = 'in'; render(); } }); await sleep(2500);
  const dom = await P1.F.evaluate(() => ({ step: rdStep, n1: document.querySelectorAll('[data-rd-o="#1"] .std-fz').length, t2: (document.querySelector('[data-rd-o="#2"] .std-fz') || {}).textContent || '', pv: (document.querySelector('#rdPv .std-fz') || {}).textContent || '', cur: RD.cur }));
  ok(dom.n1 === 0 && dom.t2 === '발급 때 표준물질 (26. 12. 20.)', '측정 화면: #2 에만 「발급 때 표준물질 (26. 12. 20.)」', dom);
  if (shot) await P1.p.screenshot({ path: shot + '_issued.png' });
  await P1.F.evaluate(async () => { await rdUse('#2'); }); await sleep(3000); const pv = await P1.F.evaluate(() => ({ cur: RD.cur, pv: (document.querySelector('#rdPv .std-fz') || {}).textContent || '', on: document.body.classList.contains('rd-pvon') }));
  ok(!pv.on || pv.pv === '발급 때 표준물질 (26. 12. 20.)', '#2 를 보고 있으면 옆 미리보기 머리에도 보임', pv);
  if (shot) await P1.p.screenshot({ path: shot + '_issued2.png' });
  await P1.F.click('[data-rd-o="#2"] .std-fz'); await P1.F.waitForSelector('.stdlog', { timeout: 15000 }); const top = await P1.F.evaluate(() => document.querySelector('.stdlog tbody tr').innerText.replace(/\s+/g, ' '));
  ok(/LOT-AFTER/.test(top), '그 표시를 누르면 연혁 (무엇이 바뀌었는지)', top);
  await putRep(false); await sleep(1000); z = await fz(); ok(z[1] === false && z[3] === null, '발급을 취소하면 표시가 없어짐', z);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
