// 저장이 도는 중에 배출구를 바꿔도 공유 폴더가 섞이지 않는가 (가짜 공유 폴더 = OPFS, 이름은 모두 지어낸 것)
//   node verify_js/switch_race.cjs work/rounds/final/시험기록부.html
//   #1 줄에 값을 넣고 자동 저장이 시작된 순간 #2 줄에 값을 넣음 → #1 폴더·측정.json 은 #1 것, #2 폴더·측정.json 은 #2 것
require('./_keepxl.cjs');   // 폴더에 기록부 엑셀이 있는 상태로 (runx 없이 돌려도 같게)
const H = require('./_fold.cjs');
let pass = 0, fail = 0; const ok = (c, m, x) => { if (c) pass++; else fail++; console.log((c ? '✓ ' : '✕ ') + m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 700))); };
(async () => {
  const t = await H.start(process.argv[2], { stacks: ['#1', '#2'] }); const p = t.p; await p.evaluate(H.inpage);
  await p.click('#rdStepNext').catch(() => {}); await p.waitForTimeout(250); await p.click('[data-rd-step="in"]').catch(() => {}); await p.waitForTimeout(400);
  for (let i = 0; i < 60; i++) { await t.idle(); const up = await p.evaluate(async () => { for (const c of ['#1', '#2']) { const m = await LVShare.readJSON(await LVShare.getDir(), [...H.path(c), LVShare.P], '측정.json'); if (!m) return false; } return true; }); if (up) break; await p.waitForTimeout(1000); }
  await p.waitForTimeout(2500); await t.idle();
  const st = () => p.evaluate(async () => { const h = await LVShare.getDir(), P = LVShare.P, j = async c => { const m = await LVShare.readJSON(h, [...H.path(c), P], '측정.json'); return m ? { head: m.head && m.head.stack, info: m.info && m.info.stack, files: Object.keys(m.files || {}) } : null; };
    const deep = async c => { const o = []; for (const d of (await H.ls(H.path(c)) || [])) if (/\/$/.test(d) && !/^_/.test(d)) for (const n of await H.ls([...H.path(c), d.replace('/', '')])) if (!/\/$/.test(n)) o.push(n); return o; };   // 로우데이터 안의 항목 폴더는 빼고 파일만
    return { cur: RD.cur, shv: SHV.path && SHV.path.join('/'), sh1: ((RD.jobs['#1'].sh || {}).path || []).join('/'), '#1': await deep('#1'), '#2': await deep('#2'), json1: await j('#1'), json2: await j('#2') }; });
  const q1 = p.locator('input[data-rd-q^="#1|"][data-rd-q*="황화수소"]').first(), q2 = p.locator('input[data-rd-q^="#2|"][data-rd-q*="황화수소"]').first();
  for (const turn of [1, 2]) {   // 두 번: 때에 따라 섞이던 것이라
    await q1.fill(turn === 1 ? '2.2' : '2.4'); await q1.press('Tab');
    await p.waitForFunction(() => SHV.busy, null, { timeout: 30000, polling: 5 });   // 4초 뒤 자동 저장이 시작됨
    await q2.fill(turn === 1 ? '1.1' : '1.3'); await q2.press('Tab');   // 저장이 도는 중에 #2 줄에 값 입력
    await p.waitForTimeout(6000); await t.idle(); await p.waitForTimeout(1500); await t.idle();
    const a = await st();
    ok(a.cur === '#2' && /#2$/.test(a.shv || '') && /#1$/.test(a.sh1 || ''), `${turn}회: 저장 자리가 배출구마다 제자리`, a);
    ok(a.json1 && a.json1.head === '#1' && a.json1.info === '#1' && a.json1.files.length === 2 && a.json1.files.every(n => /_#1_/.test(n)), `${turn}회: #1 측정.json 은 #1 값`, a.json1);
    ok(a.json2 && a.json2.head === '#2' && a.json2.info === '#2' && a.json2.files.length === 1 && /_#2_/.test(a.json2.files[0]), `${turn}회: #2 측정.json 은 #2 값`, a.json2);
    ok(a['#1'].length === 1 && a['#1'].every(n => /_#1_/.test(n)) && a['#2'].length === 1 && /_#2_/.test(a['#2'][0]), `${turn}회: 폴더의 기록부 엑셀도 제자리 (값 넣은 것만)`, [a['#1'], a['#2']]);
  }
  const r = await p.evaluate(() => ({ r1: H.res('#1').map(x => x.res.join()).join('|'), r2: H.res('#2').map(x => x.res.join()).join('|') }));
  ok(/2\.4/.test(r.r1) && /1\.3/.test(r.r2), '넣은 값이 배출구마다 그대로', r);
  ok(!t.errs.length, '화면 오류 없음', t.errs.slice(0, 3));
  console.log(`저장 중 배출구 전환: ${pass}/${pass + fail}`); await t.stop(); process.exit(fail ? 1 : 0);
})().catch(e => { console.error('✖ ' + String(e && e.stack || e).slice(0, 1500)); process.exit(1); });
