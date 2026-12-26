// 성적서 공유: 회차를 처음 여는 PC의 새 초안이 공유 폴더의 성적서(손으로 고친 것·발급완료)를 덮지 않음 — 같은 측정에 성적서가 둘이면 먼저 만든 쪽이 남음
//   node verify_js/rep_first.cjs <LABVAULT.html>
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_first.cjs <LABVAULT.html>'); process.exit(2); }
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs } = await L.pc(S, '오설록', true); let { A, path } = await L.first(p);
  T.ok(!!path, '성적서가 공유 폴더에 올라감', path);
  const srv = async () => { const j = await L.readJ(p, path); return { id: j.report.id, no: j.report.issueNo, issued: !!j.report.issued, req: j.report.requestNo, res: j.report.items.map(i => i.result).join() }; };
  const loc = async () => (await L.reps(p)).map(r => ({ id: r.id, no: r.issueNo, issued: !!r.issued, req: r.requestNo, res: r.items.map(i => i.result).join() }));
  // PC A: 결과를 손으로 고치고 의뢰문서를 넣어 발급완료
  await p.click('#repEd'); let B = await L.repFrame(p);
  await B.fill('#itemTable input.result', '12.5'); await B.fill('#f-requestNo', '대기과-777'); await B.click('#btnSave');
  await L.until(p, async () => (await srv()).req === '대기과-777'); await B.click('#btnIssue'); await L.until(p, async () => (await srv()).issued);
  const a = await srv(); T.ok(a.issued && a.req === '대기과-777' && a.res === '12.5' && !!a.no, 'A가 고쳐 발급한 성적서가 공유 폴더에 있음', a);
  await p.waitForTimeout(3500); const shv = await A.evaluate(() => SHV.path);
  // PC B: 저장값이 하나도 없는 PC가 같은 회차를 엶 (새 초안이 먼저 만들어질 수 있음)
  await p.evaluate(async () => { localStorage.clear(); sessionStorage.clear(); const dbs = await indexedDB.databases(); await Promise.all(dbs.map(d => new Promise(ok => { const q = indexedDB.deleteDatabase(d.name); q.onsuccess = q.onerror = q.onblocked = () => ok(); }))); });
  await p.goto(S.url); await p.waitForSelector('#vault'); await p.click('#vault [data-vault]').catch(() => {}); await p.waitForFunction(() => document.querySelector('.srvline[data-vault]').innerText === '서버 연결됨', null, { timeout: 30000 }).catch(() => {});
  A = await L.lab(p); await A.evaluate(pth => shOpenPath(pth), shv); await p.waitForTimeout(15000);
  const b = await srv(), bl = await loc();
  T.ok(JSON.stringify(a) === JSON.stringify(b), 'B가 회차를 연 뒤에도 공유 폴더의 성적서가 그대로 (발급번호·의뢰문서·고친 결과·발급완료)', [a, b]);
  T.ok(bl.length === 1 && JSON.stringify(bl[0]) === JSON.stringify(a), 'B 화면에도 A의 성적서 하나만', bl);
  // 다른 PC가 늦게 만든 새 초안(다른 id)이 공유 폴더 파일을 덮어 올린 경우: 이 PC의 발급완료 성적서는 그대로, 공유 폴더도 되돌림
  { const j = await L.readJ(p, path); const r = j.report; j.who = '김하나'; r.id = 'rep_otherpc1'; r.issueNo = ''; r.issued = false; r.issuedAt = ''; r.requestNo = ''; r.requestDoc = ''; r.items[0].result = '11.89'; r.createdAt = new Date().toISOString(); r.updatedAt = new Date(Date.now() + 1000).toISOString(); await L.writeJ(p, path, j); }
  await p.waitForTimeout(9000); const c = await srv(), cl = await loc();
  T.ok(cl.length === 1 && JSON.stringify(cl[0]) === JSON.stringify(a), '늦게 만든 다른 초안이 올라와도 이 PC의 성적서는 그대로', cl);
  T.ok(JSON.stringify(c) === JSON.stringify(a), '공유 폴더도 먼저 만든 성적서로 되돌아감', c);
  T.ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_first: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
