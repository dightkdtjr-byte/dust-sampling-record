// 표준물질 연혁: 두 PC가 같은 줄을 번갈아 고침 (PC1 → PC2 → PC1, 모두 10분 안) → 세 건. 가운데 단계가 사라지지 않고, 셋째 건의 옛 값은 PC2 가 넣은 값
//   (예전에는 PC1 의 셋째 고침이 PC2 건을 건너뛰어 자기 첫 건에 묶여 「처음 값 → 마지막 값」 한 건이 됨)
//   node verify_js/std_history3.cjs <빈 임시 폴더>
const { chromium, startServer, sleep, T, boot, waitFor, logJ, stdJ, shown, edit, rowOf, sync, local, me } = require('./_stdh.cjs');
(async () => { const ok = T('std_history3'); const S = startServer(process.argv[2]); const b = await chromium.launch();
  const P1 = await boot(b, S, 'PC1'), P2 = await boot(b, S, 'PC2');
  ok(await me(P1, '오설록') === '오설록' && await me(P2, '한라봉') === '한라봉', 'PC1 = 오설록 · PC2 = 한라봉');
  const i = await rowOf(P1), g = await P1.F.evaluate(i => ({ id: STD_G[i].id, lot: STD_G[i].d.lot }), i);
  const mine = j => shown(j).filter(e => e.g === g.id && e.ch.lot);
  await edit(P1, i, 'lot', 'LOT-B');
  ok(!!await waitFor(() => { const j = logJ(S); return j && mine(j).length === 1; }, 20000, 500), 'PC1 이 고친 것이 공유 폴더 연혁에 한 건');
  ok(!!await waitFor(async () => { await sync(P2); const l = await local(P2); return l.std[g.id] && l.std[g.id].lot === 'LOT-B' && l.log.length === 1; }, 45000, 2000), 'PC2 가 값과 연혁을 받음');
  await edit(P2, i, 'lot', 'LOT-C');
  ok(!!await waitFor(() => { const j = logJ(S); return j && mine(j).length === 2; }, 20000, 500), 'PC2 가 고친 것은 따로 한 건');
  ok(!!await waitFor(async () => { await sync(P1); const l = await local(P1); return l.std[g.id] && l.std[g.id].lot === 'LOT-C' && l.log.length === 2; }, 45000, 2000), 'PC1 이 PC2 의 값과 연혁을 받음');
  await edit(P1, i, 'lot', 'LOT-D');
  const j = await waitFor(() => { const j = logJ(S); return j && mine(j).length === 3 && j; }, 20000, 500), l = j ? mine(j) : mine(logJ(S) || { log: [] });
  ok(l.length === 3, '번갈아 고치면 세 건 (PC1 의 둘째 고침이 자기 첫 건에 묶이지 않음)', l.map(e => [e.who, e.ch.lot]));
  ok(l.length === 3 && l[0].who === '오설록' && l[0].ch.lot[0] === g.lot && l[0].ch.lot[1] === 'LOT-B', '첫째 건: 오설록, 처음 값 → LOT-B', l[0] && l[0].ch);
  ok(l.length === 3 && l[1].who === '한라봉' && l[1].ch.lot[0] === 'LOT-B' && l[1].ch.lot[1] === 'LOT-C', '둘째 건: 한라봉, LOT-B → LOT-C', l[1] && l[1].ch);
  ok(l.length === 3 && l[2].who === '오설록' && l[2].ch.lot[0] === 'LOT-C' && l[2].ch.lot[1] === 'LOT-D', '셋째 건: 오설록, 옛 값은 PC2 가 넣은 LOT-C → LOT-D', l[2] && l[2].ch);
  await edit(P1, i, 'lot', 'LOT-E'); await sleep(4000);
  const l2 = mine(logJ(S)); ok(l2.length === 3 && l2[2].ch.lot[0] === 'LOT-C' && l2[2].ch.lot[1] === 'LOT-E', '바로 이어서 또 고치면 자기 마지막 건에 묶음 (세 건 그대로, LOT-C → LOT-E)', l2.map(e => e.ch.lot));
  await sync(P2); await sleep(1000); const v = stdJ(S)[g.id]; ok(v && v.lot === 'LOT-E', '공유 폴더 값은 마지막 값', v);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [...(P1.errs || []), ...(P2.errs || [])].slice(0, 3));
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
