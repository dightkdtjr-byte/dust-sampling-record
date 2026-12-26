// 다른 PC가 삭제한 측정을 열어 둔 PC가 공유 폴더에 되살리지 않음 (삭제 표식) · 「다시 올리기」
//   node verify_js/flow_del_open.cjs <LABVAULT.html>
// 다른 PC가 「측정 삭제」로 공유 폴더의 측정 폴더를 지웠는데, 그 측정을 열어 둔(아무것도 안 고치는) 이 PC가 되살리는가
const H = require('./_flow.cjs');
(async () => { const T = await H.start(), R = H.report('flow_del_open'); try {
  const p = await T.newPage(true); await T.go(p, '#work'); const f = await T.lf(p);
  await T.make(p, f, { stacks: ['#1', '#2'], repno: {} }); await T.quick(f, '#1', '황화수소', '1.2'); await p.waitForTimeout(6000); await T.idle(f);
  const d0 = await T.dirs(p); console.log('만든 뒤', d0);
  // 다른 PC의 삭제가 하는 일 그대로: dropMine(측정 id, 배출구별 저장 id)
  const tag = await f.evaluate(() => window.__lvRoundIds());
  const n = await p.evaluate(async tag => { const h = await LVShare.ready(false); return h.dropMine(tag.rid, tag.ids); }, tag);
  const d1 = await T.dirs(p); console.log('다른 PC가 삭제한 직후', n, d1);
  R.chk(n === 2 && d1.length === 0, '0. 삭제로 측정 폴더 둘이 지워짐', [n, d1]);
  let d2 = null, toast = ''; for (let i = 0; i < 40; i++) { await p.waitForTimeout(1000); d2 = await T.dirs(p); const t = await f.evaluate(() => { const e = document.querySelector('#toast'); return e && e.style.display !== 'none' ? e.innerText : ''; }); if (t) toast = t; if (d2.length) break; }
  await p.waitForTimeout(8000); d2 = await T.dirs(p);
  const st = await f.evaluate(() => ({ st: shStatus(), msg: SHV.msg })); console.log('40초 안', d2, JSON.stringify(st), 'toast:', toast, 'dialogs', T.dialogs);
  R.chk(d2.length === 0, '1. 열어만 둔 PC가 지운 측정을 공유 폴더에 되살리지 않음', d2);
  R.chk(/삭제|지워/.test(toast + JSON.stringify(st)), '2. 이 PC에 「다른 PC에서 삭제됨」 알림', [toast, st]);
  // 「다시 올리기」: 표식을 치우고 전에 쓰던 폴더 번호로 다시 올림
  await f.evaluate(() => { const b = document.querySelector('#shReup'); if (b) b.click(); else shReup(); });
  let d3 = []; for (let i = 0; i < 60; i++) { await p.waitForTimeout(1000); d3 = await T.dirs(p); if (d3.length >= 2) break; } await p.waitForTimeout(3000); await T.idle(f); d3 = (await T.dirs(p)).sort();
  R.chk(JSON.stringify(d3) === JSON.stringify(d0.slice().sort()), '3. 「다시 올리기」를 누르면 같은 번호의 폴더로 다시 올라감', [d0, d3]);
  await p.waitForTimeout(17000); const st2 = await f.evaluate(() => SHV.msg);
  R.chk(st2 !== 'gone' && (await T.dirs(p)).length === 2, '4. 다시 올린 뒤에는 멈추지 않음', st2);
} catch (e) { console.log('ERR', String(e.stack || e).slice(0, 900)); } R.done(); await T.close(); })();
