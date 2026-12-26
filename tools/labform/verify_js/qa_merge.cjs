// QA/QC: 두 PC가 다른 사람·같은 사람의 다른 칸을 각각 고쳐도 둘 다 남음 (올릴 때 서버 것을 읽어 고친 칸만 덮어씀)
//   node verify_js/qa_merge.cjs <빈 임시 폴더>   (work/LABVAULT.html 을 씀)
const { chromium, fs, startServer, pc, readShare, sleep, T, F1 } = require('./_pcs.cjs');
(async () => { const ok = T('qa_merge'); const root = process.argv[2]; const S = startServer(root); const b = await chromium.launch();
  const K = k => `${F1}|시험기록부|0|${k}`;
  const P1 = await pc(b, S, { name: 'PC1' }), P2 = await pc(b, S, { name: 'PC2' });
  await P1.open(); await P1.qaOpen(); console.log('PC1 st', await P1.st());
  await P1.add('오설록'); await P1.set(K('acc'), '98.7'); await P1.set(K('mdl'), '0.031');
  await sleep(3000); let sh = readShare(S); ok(sh['오설록.json'] && sh['오설록.json'].v[K('acc')] === 98.7, 'PC1 값이 공유 폴더에 올라감', Object.keys(sh));
  await P2.open(); await P2.qaOpen(); console.log('PC2 st', await P2.st());
  let q2; for (let i = 0; i < 20; i++) { q2 = await P2.qa(); if (q2.people['오설록']) break; await sleep(500); }
  ok(q2.people['오설록'] && q2.people['오설록'].v[K('acc')] === 98.7, 'PC2 가 열자마자 오설록 값을 받음', q2);
  ok(q2.me === '', 'PC2 의 이 PC 실험자는 PC1 것을 따라가지 않음(비어 있음)', q2.me);
  console.log('PC2 화면에 사람 단추:', await P2.F.$$eval('.qa-p', x => x.map(e => e.textContent)));
  // PC2: 김하나 추가 (PC2 의 me)
  await P2.add('김하나'); await P2.set(K('acc'), '101.5');
  q2 = await P2.qa(); ok(q2.me === '김하나', 'PC2 에서 처음 추가한 사람이 PC2 실험자', q2.me);
  // 동시에: PC1 오설록 prec, PC2 김하나 prec
  await Promise.all([P1.set(K('prec'), '1.1'), P2.set(K('prec'), '2.2')]);
  await sleep(3000); sh = readShare(S);
  ok(sh['오설록.json'].v[K('prec')] === 1.1 && sh['김하나.json'] && sh['김하나.json'].v[K('prec')] === 2.2 && sh['김하나.json'].v[K('acc')] === 101.5, '동시에 다른 사람을 고쳐도 둘 다 남음', Object.fromEntries(Object.entries(sh).map(([k, v]) => [k, v.v])));
  // 30초 주기 대신 직접 당김
  await P1.F.evaluate(() => qaPull()); await P2.F.evaluate(() => qaPull());
  const q1 = await P1.qa(); q2 = await P2.qa();
  ok(q1.people['김하나'] && q1.people['김하나'].v[K('prec')] === 2.2 && q1.people['오설록'].v[K('prec')] === 1.1, 'PC1: 두 사람 값 모두', q1);
  ok(q2.people['오설록'].v[K('prec')] === 1.1 && q2.people['김하나'].v[K('prec')] === 2.2, 'PC2: 두 사람 값 모두', q2);
  ok(q1.me === '오설록' && q2.me === '김하나', 'me 는 PC마다 따로', [q1.me, q2.me]);
  // 같은 사람의 서로 다른 칸을 두 PC 가 (당기기 전에) 고침 → 사람 단위 최신 우선이라 한쪽 칸이 사라지는가
  await P1.pick('오설록'); await P1.set(K('blank'), '0.01'); await sleep(2500);
  await P2.pick('오설록'); await P2.F.waitForSelector(`input[data-qa="${K('loq')}"]`); await P2.set(K('loq'), '0.5'); await sleep(2500);   // PC2 는 PC1 의 blank 를 아직 안 받음
  sh = readShare(S); console.log('  서버 오설록:', JSON.stringify(sh['오설록.json'].v));
  ok(sh['오설록.json'].v[K('blank')] === 0.01 && sh['오설록.json'].v[K('loq')] === 0.5, '같은 사람의 다른 칸을 두 PC 가 30초 안에 각각 고쳐도 둘 다 남음', sh['오설록.json'].v);
  await P1.F.evaluate(() => qaPull()); const q1b = await P1.qa(); console.log('  PC1 오설록:', JSON.stringify(q1b.people['오설록'].v));
  ok(!P1.errs.length && !P2.errs.length, '화면 오류 없음', [P1.errs, P2.errs]);
  ok.done(); await b.close(); S.srv.close(); })().catch(e => { console.error(String(e).slice(0, 1500)); process.exit(1); });
