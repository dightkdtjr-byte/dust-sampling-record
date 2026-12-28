// 성적서 공유: 이 PC가 이미 저장한 것보다 새것이 아닌 사본은 겹친 수정으로 보지 않음 (묻는 창 없음)
//   node verify_js/rep_stale_copy.cjs <LABVAULT.html>
// 예전에는 __lvPutReport 가 「받은 것이 더 새것인가」를 보지 않아서: repSync 가 저장 직전에 찍어 둔 옛 사본을 저장 뒤에 건네면(겹친 타이밍) 겹치지 않았는데도 묻는 창이 뜸
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs, dlg } = await L.pc(S, '오설록', true); const { path } = await L.first(p);
  await p.click('#repEd'); const B = await L.repFrame(p);
  const old = await L.readJ(p, path);   // 공유 폴더에 있던 사본 (저장 전)
  await B.fill('#f-requestNo', '대기과-1'); await B.click('#btnSave'); await L.until(p, async () => (await L.readJ(p, path)).report.requestNo === '대기과-1', 20000);
  await B.fill('#f-requestNo', '대기과-2');   // 다시 고치는 중
  const r = await p.evaluate(o => frames.report.contentWindow.__lvPutReport({ report: o.report, permit: o.permit }), old);   // 늦게 도착한 옛 사본
  dlg.accept = true; dlg.seen.length = 0; await B.click('#btnSave'); await p.waitForTimeout(3000);
  console.log('put →', r, 'dialogs', dlg.seen.map(x => x.slice(0, 40)));
  T.ok(dlg.seen.length === 0, '이미 저장한 것보다 옛 사본이 늦게 와도 저장할 때 묻지 않음', dlg.seen);
  console.log(`rep_stale_copy: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
