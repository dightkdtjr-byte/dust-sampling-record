// 성적서 공유: 겹친 수정은 「저장」뿐 아니라 「발급완료」에서도 덮기 전에 물음
//   node verify_js/rep_issue_ask.cjs <LABVAULT.html>
// 고치는 중에 다른 PC 수정이 들어온 상태에서 「저장」이 아니라 「발급완료」를 누르면 묻는가
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs, dlg } = await L.pc(S, '오설록', true); const { path } = await L.first(p);
  const srv = async () => { const j = await L.readJ(p, path); return { req: j.report.requestNo, res: j.report.items.map(i => i.result).join(), issued: !!j.report.issued, who: j.who }; };
  const scr = () => p.evaluate(() => { const w = frames.report.contentWindow; return { top: (t => t && t.innerText)(document.querySelector('.toast')) }; });
  const other = async v => { const j = await L.readJ(p, path); j.who = '김하나'; j.report.items[0].result = v; j.report.updatedAt = new Date(Date.now() + 500).toISOString(); await L.writeJ(p, path, j); };
  await p.click('#repEd'); const B = await L.repFrame(p);
  await B.fill('#f-requestNo', '대기과-777'); await other('13.1');
  const t1 = await L.until(p, async () => /다른 PC에서 이 성적서를 고쳐 저장했습니다/.test((await scr()).top || ''), 15000);
  console.log('알림', !!t1, JSON.stringify(await srv()));
  dlg.accept = false; dlg.seen.length = 0; await B.click('#btnIssue'); await p.waitForTimeout(9000);
  const v = await srv(); console.log('발급완료 누른 뒤 공유 폴더', JSON.stringify(v), 'dialogs', dlg.seen);
  T.ok(dlg.seen.some(m => /다른 PC/.test(m)), '겹친 상태에서 발급완료를 누르면 덮기 전에 물음', dlg.seen);
  T.ok(v.res === '13.1', '다른 PC가 고친 결과 13.1 이 말없이 덮이지 않음', v);
  console.log(`rep_issue_ask: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
