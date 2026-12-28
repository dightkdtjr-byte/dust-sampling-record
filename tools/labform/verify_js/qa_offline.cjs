// QA/QC: PC1 이 연결이 끊긴 채 오설록의 정확도를 고치고 프로그램을 닫음 → 그 뒤 PC2 가 오설록의 다른 칸(mdl)을 고침 → PC1 을 다시 열면 끊긴 동안 고친 값이 남는가
const { chromium, startServer, sleep, T, KC, boot, qaPage, readShare } = require('./_pcx.cjs');
(async () => { const ok = T('qa_offline'); const S = startServer(process.argv[2]); const b = await chromium.launch(); const close = process.argv[3] !== 'stay';
  const P1 = await boot(b, S, 'PC1'); await qaPage(P1); await P1.add('오설록'); await P1.set(KC('acc'), '98.7'); await sleep(4000);
  const P2 = await boot(b, S, 'PC2'); await qaPage(P2); await P2.F.waitForSelector('.qa-p:text-is("오설록")', { timeout: 40000 });
  await P1.ctx.route('**/__lv/**', r => r.abort()); await sleep(500);
  await P1.pick('오설록'); await P1.set(KC('acc'), '97.3'); await sleep(4000);
  console.log('  끊긴 채 고친 뒤 PC1', JSON.stringify((await P1.qa()).people['오설록']), '공유 폴더', JSON.stringify(readShare(S)['오설록.json'].v));
  if (close) await P1.p.close();
  await sleep(1500); await P2.pick('오설록'); await P2.set(KC('mdl'), '0.031'); await sleep(4000); console.log('  PC2 가 mdl 넣은 뒤 공유 폴더', JSON.stringify(readShare(S)['오설록.json'].v));
  await P1.ctx.unroute('**/__lv/**'); if (close) { await P1.boot(); await qaPage(P1); }
  await sleep(45000);
  const a = (await P1.qa()).people['오설록'], sv = readShare(S)['오설록.json'].v; console.log('  PC1 다시 ' + (close ? '연' : '연결된') + ' 뒤 45초: PC1', JSON.stringify(a && a.v), '공유 폴더', JSON.stringify(sv));
  ok(a && a.v[KC('acc')] === 97.3, 'PC1: 끊긴 동안 고친 정확도 97.3 이 남음', a && a.v);
  ok(sv[KC('acc')] === 97.3 && sv[KC('mdl')] === 0.031, '공유 폴더: PC1 의 97.3 과 PC2 의 mdl 둘 다', sv);
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
