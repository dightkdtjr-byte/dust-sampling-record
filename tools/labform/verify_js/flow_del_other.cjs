// 두 PC가 같은 날 같은 사업장의 다른 배출구를 따로 측정 → 한 PC가 자기 진행 중 측정을 삭제하면 다른 PC 폴더는?
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_del_other'); try {
  let p = await T.newPage(true); await T.go(p, '#work'); let f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1'], repno: { '#1': 'MAMO-2026-01' } }); await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(5500); await T.idle(f);
  const idA = await f.evaluate(() => RD.id); console.log('PC-A', idA, await T.dirs(p));
  // PC-B: 브라우저 값만 비움
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); for (const d of await indexedDB.databases()) await new Promise(r => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => r(); }); });
  await p.close(); p = await T.newPage(false); await T.go(p, '#work'); f = await T.lf(p); await p.waitForTimeout(1000);
  await T.make(p, f, { stacks: ['#2'], repno: { '#2': 'MAMO-2026-02' } }); await T.quick(f, '#2', '황화수소', '2.5'); await p.waitForTimeout(5500); await T.idle(f);
  const idB = await f.evaluate(() => RD.id), d1 = await T.dirs(p); console.log('PC-B', idB, d1, 'PC-B 측정의 배출구', await f.evaluate(() => RD.stacks));
  R.chk(idA !== idB && d1.length === 2, '0. 두 PC가 따로 만든 측정 둘 (폴더 01 #1 · 02 #2)', d1);
  await T.go(p, '#'); await p.waitForSelector('[data-cur-del]', { timeout: 20000 }); await p.click('[data-cur-del]');
  let d2 = null; for (let i = 0; i < 16; i++) { await p.waitForTimeout(500); d2 = await T.dirs(p); if (d2.length < 2) { await p.waitForTimeout(1500); d2 = await T.dirs(p); break; } }
  console.log('PC-B 가 삭제한 뒤', d2, T.dialogs.slice(-1));
  R.chk(d2.length === 1 && /#1$/.test(d2[0]), '1. PC-B 가 자기 측정(#2)을 삭제해도 PC-A 의 #1 폴더(값 든 시험기록부)는 남음', d2);
  console.log('errs', T.errs);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
