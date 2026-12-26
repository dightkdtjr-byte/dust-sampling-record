// 성적서 공유: 발급완료한 성적서는 다른 PC의 발급 전 초안에 덮이지 않음 (먼저 만든 쪽보다 발급완료가 먼저)
//   node verify_js/rep_issued_first.cjs <LABVAULT.html>
// 발급완료한 성적서 vs 다른 PC가 「먼저 만든」 빈 초안(공유 폴더가 끊긴 동안 만든 것)이 나중에 올라온 경우
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs, dlg } = await L.pc(S, '오설록', true); let { A, path } = await L.first(p);
  const srv = async () => { const j = await L.readJ(p, path); return { id: j.report.id, no: j.report.issueNo, issued: !!j.report.issued, req: j.report.requestNo, res: j.report.items.map(i => i.result).join(), c: j.report.createdAt }; };
  const loc = async () => (await L.reps(p)).map(r => ({ id: r.id, no: r.issueNo, issued: !!r.issued, req: r.requestNo, res: r.items.map(i => i.result).join(), c: r.createdAt }));
  await p.click('#repEd'); let B = await L.repFrame(p);
  await B.fill('#itemTable input.result', '12.5'); await B.fill('#f-requestNo', '대기과-777'); await B.click('#btnSave');
  await L.until(p, async () => (await srv()).req === '대기과-777'); await B.click('#btnIssue'); await L.until(p, async () => (await srv()).issued);
  const a = await srv(); console.log('A 발급', JSON.stringify(a));
  await p.waitForTimeout(3000);
  // 다른 PC: 공유 폴더가 끊긴 동안 A보다 먼저 만든 빈 초안(다른 id)을, 다시 연결되자 올림
  { const j = await L.readJ(p, path); const r = j.report; j.who = '김하나'; r.id = 'rep_otherpc0'; r.issueNo = ''; r.issued = false; r.issuedAt = ''; r.requestNo = ''; r.requestDoc = ''; r.items.forEach(i => { i.result = ''; }); r.createdAt = new Date(Date.parse(a.c) - 3600e3).toISOString(); r.updatedAt = new Date(Date.parse(a.c) - 3500e3).toISOString(); await L.writeJ(p, path, j); }
  await p.waitForTimeout(12000); const c = await srv(), cl = await loc();
  console.log('뒤 공유 폴더', JSON.stringify(c)); console.log('뒤 이 PC', JSON.stringify(cl)); console.log('dialogs', dlg.seen);
  T.ok(cl.some(x => x.id === a.id && x.issued && x.res === '12.5'), '먼저 만든 빈 초안이 올라와도 이 PC의 발급완료 성적서가 남음', cl);
  T.ok(c.id === a.id && c.issued, '공유 폴더에도 발급완료 성적서가 남음', c);
  console.log(`rep_issued_first: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
