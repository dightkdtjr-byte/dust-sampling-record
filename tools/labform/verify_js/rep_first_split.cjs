// 성적서 공유: 다른 PC가 이미 「일부 먼저 발급」으로 나눠 둔 측정을 처음 여는 PC의 새 초안은 올라가지 않고, 나눈 성적서 둘이 그대로 남음
//   node verify_js/rep_first_split.cjs <LABVAULT.html>
const L = require('./_replv.cjs'); const [html] = process.argv.slice(2);
if (!html) { console.error('쓰는 법: node verify_js/rep_first_split.cjs <LABVAULT.html>'); process.exit(2); }
L.html(html); const T = L.check();
(async () => {
  const S = await L.start(); const { p, errs } = await L.pc(S, '오설록', true); const { path } = await L.first(p);
  const mine = (await L.reps(p))[0], j = await L.readJ(p, path), dir = path.replace(/[^/]+$/, '');
  // 다른 PC(김하나)가 먼저 만들어 나눠 둔 성적서 둘 (-1 발급완료, -2 발급 전)을 공유 폴더에 둠
  const part = (id, n, issued) => { const x = JSON.parse(JSON.stringify(j)); x.who = '김하나'; const r = x.report; r.id = id; r.splitBase = '견본-2026-0007'; r.splitPart = n; r.issueNo = '견본-2026-0007-' + n; r.issued = issued; r.issuedAt = issued ? '2026-01-02' : ''; r.createdAt = '2026-01-01T00:00:0' + n + '.000Z'; r.updatedAt = '2026-01-02T00:00:00.000Z'; r.items[0].result = n === 1 ? '12.5' : ''; return x; };
  await L.writeJ(p, dir + '성적서_#1-1.json', part('rep_part1', 1, true)); await L.writeJ(p, dir + '성적서_#1-2.json', part('rep_part2', 2, false));
  await p.evaluate(async path => { let d = await navigator.storage.getDirectory(); const a = path.split('/'); for (const x of a.slice(0, -1)) d = await d.getDirectoryHandle(x); await d.removeEntry(a[a.length - 1]); }, path);
  await p.waitForTimeout(10000);
  const loc = (await L.reps(p)).map(r => [r.id, r.splitPart || 0, !!r.issued, r.items.map(i => i.result).join()]).sort(), files = (await L.tree(p)).filter(x => /성적서_.*\.json$/.test(x)).map(x => x.split('/').pop()).sort();
  T.ok(JSON.stringify(loc) === JSON.stringify([['rep_part1', 1, true, '12.5'], ['rep_part2', 2, false, '']]), '이 PC에는 나눈 성적서 둘만 (새 초안은 없어짐, 발급완료 값 그대로)', loc);
  T.ok(JSON.stringify(files) === JSON.stringify(['성적서_#1-1.json', '성적서_#1-2.json']), '새 초안이 공유 폴더에 올라가지 않음', files);
  T.ok(!loc.some(x => x[0] === mine.id), '새 초안 id 없음', mine.id);
  T.ok(!errs.length, '화면 오류 없음', errs);
  console.log(`rep_first_split: ${T.pass}/${T.pass + T.fail} 통과`); await S.b.close(); S.srv.close(); process.exit(T.fail ? 1 : 0);
})().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
