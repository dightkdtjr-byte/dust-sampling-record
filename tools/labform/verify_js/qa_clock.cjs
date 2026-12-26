// QA/QC: PC2 의 시계가 10분 느림. 서로 다른 칸 고치기 · 지우기가 제대로 퍼지는가
const { chromium, startServer, sleep, T, KC, boot, qaPage, readShare } = require('./_pcx.cjs');
(async () => { const ok = T('qa_clock'); const S = startServer(process.argv[2]); const b = await chromium.launch(); const skew = +(process.argv[3] || -600000);
  const P1 = await boot(b, S, 'PC1'); await qaPage(P1); await P1.add('오설록'); await P1.set(KC('acc'), '98.7'); await P1.add('김하나'); await P1.set(KC('acc'), '101.5'); await sleep(4000);
  const P2 = await boot(b, S, 'PC2(시계 느림)', { fn: off => { const D = Date; class FD extends D { constructor(...a) { if (a.length) super(...a); else super(D.now() + off); } static now() { return D.now() + off; } } window.Date = FD; }, arg: skew });
  await qaPage(P2); await P2.F.waitForSelector('.qa-p:text-is("김하나")', { timeout: 40000 });
  console.log('  PC2 시계', await P2.F.evaluate(() => new Date().toISOString()), '실제', new Date().toISOString());
  await P2.pick('오설록'); await P2.set(KC('mdl'), '0.031'); await sleep(4000);
  let sv = readShare(S)['오설록.json']; console.log('  PC2 가 mdl 넣은 뒤 공유 폴더 오설록', JSON.stringify(sv));
  ok(sv.v[KC('acc')] === 98.7 && sv.v[KC('mdl')] === 0.031, '시계 느린 PC2 가 넣은 mdl 이 공유 폴더에 (acc 도 그대로)', sv.v);
  await sleep(36000); let q1 = (await P1.qa()).people['오설록']; ok(q1 && q1.v[KC('mdl')] === 0.031, 'PC1 이 PC2 의 mdl 을 받음', q1 && q1.v);
  await qaPage(P1); await P1.pick('오설록'); await P1.set(KC('prec'), '1.1'); await sleep(36000);
  let q2 = (await P2.qa()).people['오설록']; ok(q2 && q2.v[KC('prec')] === 1.1 && q2.v[KC('mdl')] === 0.031, 'PC2 가 PC1 의 prec 을 받음 (mdl 도 그대로)', q2 && q2.v);
  // PC1 이 방금(1분 안) 김하나 값을 고침 → 시계 느린 PC2 가 김하나를 지움
  await P1.pick('김하나'); await P1.set(KC('prec'), '2.2'); await sleep(36000);
  await qaPage(P2); await P2.pick('김하나'); await P2.F.click('#qaDel'); await sleep(5000);
  console.log('  PC2 가 김하나 지운 뒤 공유 폴더', JSON.stringify(readShare(S)['김하나.json']));
  await sleep(70000);
  const a = Object.keys((await P1.qa()).people), c = Object.keys((await P2.qa()).people), sj = readShare(S)['김하나.json'];
  console.log('  70초 뒤 PC1', JSON.stringify(a), 'PC2', JSON.stringify(c), '공유 폴더 김하나', JSON.stringify(sj).slice(0, 200));
  ok(!a.includes('김하나') && !c.includes('김하나') && sj && sj.gone, '시계 느린 PC2 가 지운 김하나가 두 PC 모두에서 사라지고 되살아나지 않음', { PC1: a, PC2: c, gone: sj && sj.gone });
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs.slice(0, 2), P2.errs.slice(0, 2)]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
