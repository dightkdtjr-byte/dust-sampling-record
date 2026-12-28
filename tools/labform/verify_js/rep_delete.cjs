// 성적서 공유: 지운 성적서가 되살아나지 않음(공유 폴더 사본도 지우고 표식을 둠), 그 뒤 새로 만든 성적서는 그대로 · 발급완료를 취소하면 측정 폴더의 시험성적서 엑셀을 치움
//   node verify_js/rep_delete.cjs <LABVAULT.html>
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_delete.cjs <LABVAULT.html>'); process.exit(2); }
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs } = await L.pc(S, '오설록', true); const { path } = await L.first(p);
  const files = async re => (await L.tree(p)).filter(x => re.test(x));
  const loc = async () => (await L.reps(p)).map(r => ({ id: r.id, no: r.issueNo, issued: !!r.issued, res: r.items.map(i => i.result).join() }));
  await p.click('#repEd'); const B = await L.repFrame(p);
  // ① 발급완료 → 측정 폴더에 엑셀, 발급 취소 → 엑셀을 치움 (성적서 값 파일은 그대로)
  await B.click('#btnSave'); await p.waitForTimeout(1500); await B.click('#btnIssue');
  const x1 = await L.until(p, async () => { const f = await files(/시험성적서\(.*\)\.xlsx$/); return f.length && f; }, 20000);
  T.ok(x1 && x1.length === 1, '발급완료: 측정 폴더에 시험성적서 엑셀', x1);
  T.ok(x1 && /\(.*\D01\)\.xlsx$/.test(x1[0]), '첫 발급번호는 두 자리 (…-01)', x1);
  await B.click('#btnIssue'); const gone = await L.until(p, async () => !(await files(/시험성적서\(.*\)\.xlsx$/)).length, 20000);
  T.ok(!!gone, '발급 취소: 넣어 둔 엑셀을 치움', await files(/시험성적서/));
  T.ok((await files(/성적서_#1\.json$/)).length === 1 && (await loc()).length === 1 && !(await loc())[0].issued, '발급 취소 뒤 성적서는 그대로 (발급 안 됨)', await loc());
  await B.click('#btnIssue'); T.ok(!!(await L.until(p, async () => (await files(/시험성적서\(.*\)\.xlsx$/)).length === 1, 20000)), '다시 발급하면 엑셀을 다시 넣음', await files(/시험성적서/));
  await B.click('#btnIssue'); await L.until(p, async () => !(await files(/시험성적서\(.*\)\.xlsx$/)).length, 20000);
  // ② 삭제 → 되살아나지 않고 공유 폴더 사본도 없어짐
  const old = await L.readJ(p, path), id = old.report.id;
  await p.evaluate(() => { location.hash = '#rep=reports'; }); await p.waitForTimeout(1500);
  await B.evaluate(id => window.__lvOpenReport(id), id); await B.waitForTimeout(800);
  await B.click('#btnDel'); await B.waitForTimeout(300); await B.click('#btnDel'); await p.waitForTimeout(9000);
  T.ok((await loc()).length === 0, '삭제 9초 뒤에도 성적서 0건 (되살아나지 않음)', await loc());
  T.ok(!(await files(/성적서_#1\.json$/)).length, '공유 폴더의 성적서 사본도 지워짐', await files(/성적서/));
  T.ok((await files(/삭제_.*\.json$/)).length === 1, '삭제 표식을 둠', await files(/삭제_/));
  // ③ 표식을 아직 못 본 다른 PC가 예전 사본을 다시 올려도 되살아나지 않음
  await L.writeJ(p, path, old); await p.waitForTimeout(8000);
  T.ok((await loc()).length === 0 && !(await files(/성적서_#1\.json$/)).length, '다른 PC가 예전 사본을 다시 올려도 지워진 채', [await loc(), await files(/성적서_/)]);
  // ④ 같은 측정에 새로 만든 성적서(다른 id)는 그대로 남고 공유 폴더에 올라감
  await p.evaluate(() => { location.hash = '#work'; }); await p.waitForTimeout(800);
  await p.evaluate(() => lvReport('#1', 'edit')); await p.waitForTimeout(9000);
  const l4 = await loc(), j4 = (await files(/성적서_#1\.json$/)).length ? await L.readJ(p, path) : null;
  T.ok(l4.length === 1 && l4[0].id !== id, '삭제 뒤 새로 만든 성적서는 남음', l4);
  T.ok(j4 && j4.report.id === l4[0].id, '새 성적서가 공유 폴더에 올라감', j4 && j4.report.id);
  T.ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_delete: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
